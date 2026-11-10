"""LibreOffice recalculation and cached-value injection."""

from __future__ import annotations

import os
import re
import shutil
import signal
import subprocess
import tempfile
import zipfile
from datetime import date, datetime
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

from app.core.errors import ProcessingError
from app.workbook.io import load_workbook_safe

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
ERROR_VALUES = {"#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}
XMLNS_RE = re.compile(r'xmlns(?::([A-Za-z0-9_.-]+))?="([^"]+)"')


def _sheet_parts(path: Path) -> dict[str, str]:
    """Map worksheet names to their package part names."""

    with zipfile.ZipFile(path) as archive:
        workbook_xml = ET.fromstring(archive.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))

    relationships = {
        rel.get("Id"): rel.get("Target", "")
        for rel in rels_xml.findall(f"{{{PACKAGE_REL_NS}}}Relationship")
    }

    parts: dict[str, str] = {}
    for sheet in workbook_xml.findall(f"{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        name = sheet.get("name")
        rel_id = sheet.get(f"{{{REL_NS}}}id")
        target = relationships.get(rel_id, "")
        if not name or not target:
            continue
        if target.startswith("/"):
            part = target.lstrip("/")
        else:
            part = f"xl/{target}"
        parts[name] = part
    return parts


def _register_namespaces(xml_bytes: bytes) -> None:
    text = xml_bytes.decode("utf-8", errors="ignore")
    for prefix, uri in XMLNS_RE.findall(text):
        try:
            ET.register_namespace(prefix or "", uri)
        except ValueError:
            continue


def _serialise(value: object) -> tuple[str | None, str]:
    """Return the XLSX cell type and value text for a cached result."""

    if isinstance(value, bool):
        return "b", "1" if value else "0"
    if isinstance(value, datetime):
        return "n", repr(float(to_excel(value)))
    if isinstance(value, date):
        return "n", repr(float(to_excel(datetime.combine(value, datetime.min.time()))))
    if isinstance(value, (int, float)):
        return "n", repr(value)
    if isinstance(value, str):
        if value in ERROR_VALUES or value.startswith("#"):
            return "e", value
        return "str", value
    return "str", str(value)


def inject_cached_values(target_path: Path, recalculated_path: Path) -> int:
    """Copy recalculated formula results into the target workbook package.

    The target keeps its own formulas, styles, defined names, and print
    settings; only the cached ``<v>`` values are replaced.
    """

    # Read-only workbooks stream cells instead of materializing every cell and
    # style. Injection only needs formula coordinates and their recalculated
    # values, so full workbook copies would waste seconds and gigabytes.
    formula_workbook = load_workbook_safe(
        target_path, data_only=False, read_only=True
    )
    formula_coordinates: dict[str, set[str]] = {}
    try:
        for worksheet in formula_workbook.worksheets:
            formula_coordinates[worksheet.title] = {
                cell.coordinate
                for row in worksheet.iter_rows()
                for cell in row
                if isinstance(cell.value, str) and cell.value.startswith("=")
            }
    finally:
        formula_workbook.close()

    value_workbook = load_workbook_safe(
        recalculated_path, data_only=True, read_only=True
    )
    values_by_sheet: dict[str, dict[str, object]] = {}
    try:
        for worksheet in value_workbook.worksheets:
            coordinates = formula_coordinates.get(worksheet.title, set())
            values: dict[str, object] = {}
            if coordinates:
                for row_number, row in enumerate(
                    worksheet.iter_rows(), start=1
                ):
                    for column_number, cell in enumerate(row, start=1):
                        coordinate = (
                            f"{get_column_letter(column_number)}{row_number}"
                        )
                        if coordinate in coordinates:
                            values[coordinate] = cell.value
                for coordinate in coordinates:
                    values.setdefault(coordinate, None)
            values_by_sheet[worksheet.title] = values
    finally:
        value_workbook.close()

    parts = _sheet_parts(target_path)
    part_to_sheet = {part: name for name, part in parts.items()}

    handle, temp_name = tempfile.mkstemp(
        prefix=f".{target_path.stem}-values-", suffix=".xlsx", dir=target_path.parent
    )
    os.close(handle)
    temp_path = Path(temp_name)
    injected = 0

    try:
        with zipfile.ZipFile(target_path) as source, zipfile.ZipFile(
            temp_path, "w", zipfile.ZIP_DEFLATED
        ) as target:
            for info in source.infolist():
                data = source.read(info.filename)
                sheet_name = part_to_sheet.get(info.filename)
                if sheet_name is not None:
                    _register_namespaces(data)
                    root = ET.fromstring(data)
                    values = values_by_sheet.get(sheet_name, {})

                    for cell in root.iter(f"{{{MAIN_NS}}}c"):
                        formula = cell.find(f"{{{MAIN_NS}}}f")
                        if formula is None:
                            continue
                        coordinate = cell.get("r")
                        if coordinate not in values:
                            continue
                        value = values[coordinate]
                        value_element = cell.find(f"{{{MAIN_NS}}}v")

                        if value is None:
                            if value_element is not None:
                                cell.remove(value_element)
                            continue

                        if value_element is None:
                            value_element = ET.SubElement(cell, f"{{{MAIN_NS}}}v")

                        cell_type, text = _serialise(value)
                        if cell_type is not None:
                            cell.set("t", cell_type)
                        value_element.text = text
                        injected += 1

                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)

                target.writestr(info, data)

        shutil.copymode(target_path, temp_path)
        os.replace(temp_path, target_path)
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)

    return injected


def recalculate_workbook(
    input_path: Path,
    work_dir: Path,
    profile_root: Path,
    *,
    binary: str = "soffice",
    timeout_seconds: int = 300,
) -> Path:
    """Recalculate a workbook in an isolated LibreOffice process."""

    work_dir.mkdir(parents=True, exist_ok=True)
    profile_root.mkdir(parents=True, exist_ok=True)
    profile = Path(tempfile.mkdtemp(prefix="lo-profile-", dir=profile_root))
    output_dir = Path(tempfile.mkdtemp(prefix="lo-output-", dir=work_dir))

    command = [
        binary,
        "--headless",
        "--norestore",
        "--nolockcheck",
        "--nodefault",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile.as_uri()}",
        "--convert-to",
        "xlsx",
        "--outdir",
        str(output_dir),
        str(input_path),
    ]

    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        start_new_session=True,
    )
    try:
        try:
            stdout, stderr = process.communicate(timeout=timeout_seconds)
        except subprocess.TimeoutExpired as exc:
            os.killpg(process.pid, signal.SIGKILL)
            process.communicate()
            raise ProcessingError("LibreOffice recalculation timed out.") from exc

        if process.returncode != 0:
            raise ProcessingError("LibreOffice recalculation failed.")

        output_path = output_dir / input_path.name
        if not output_path.exists():
            raise ProcessingError("LibreOffice did not produce a recalculated workbook.")
        return output_path
    finally:
        shutil.rmtree(profile, ignore_errors=True)
