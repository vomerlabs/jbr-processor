"""Package-level external-link cleanup."""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

EXTERNAL_LINK_PREFIX = "xl/externalLinks/"
EXTERNAL_LINK_REL_RE = re.compile(
    r"<Relationship\b[^>]*Type=\"[^\"]*/externalLink\"[^>]*/>", re.IGNORECASE
)
EXTERNAL_REFERENCES_RE = re.compile(
    r"<externalReferences>.*?</externalReferences>|<externalReferences\s*/>",
    re.IGNORECASE | re.DOTALL,
)
CONTENT_TYPE_OVERRIDE_RE = re.compile(
    r"<Override\b[^>]*PartName=\"/xl/externalLinks/[^\"]*\"[^>]*/>", re.IGNORECASE
)


def count_external_link_parts(path: Path) -> int:
    try:
        with zipfile.ZipFile(path) as archive:
            return sum(
                1
                for name in archive.namelist()
                if name.startswith(EXTERNAL_LINK_PREFIX)
            )
    except zipfile.BadZipFile:
        return 0


def strip_external_links(path: Path) -> int:
    """Remove external-link parts and relationships from an XLSX package.

    Returns the number of package parts removed.
    """

    removed = 0
    handle, temp_name = tempfile.mkstemp(
        prefix=f".{path.stem}-", suffix=".xlsx", dir=path.parent
    )
    os.close(handle)
    temp_path = Path(temp_name)

    try:
        with zipfile.ZipFile(path) as source, zipfile.ZipFile(
            temp_path, "w", zipfile.ZIP_DEFLATED
        ) as target:
            for info in source.infolist():
                name = info.filename
                if name.startswith(EXTERNAL_LINK_PREFIX):
                    removed += 1
                    continue

                data = source.read(name)
                if name == "xl/workbook.xml":
                    text = data.decode("utf-8")
                    text = EXTERNAL_REFERENCES_RE.sub("", text)
                    data = text.encode("utf-8")
                elif name == "xl/_rels/workbook.xml.rels":
                    text = data.decode("utf-8")
                    text = EXTERNAL_LINK_REL_RE.sub("", text)
                    data = text.encode("utf-8")
                elif name == "[Content_Types].xml":
                    text = data.decode("utf-8")
                    text = CONTENT_TYPE_OVERRIDE_RE.sub("", text)
                    data = text.encode("utf-8")

                target.writestr(info, data)

        shutil.copymode(path, temp_path)
        os.replace(temp_path, path)
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)

    return removed
