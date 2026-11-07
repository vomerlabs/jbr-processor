"""Upload, filename, job-id, and package-safety helpers."""

from __future__ import annotations

import hashlib
import re
import secrets
import zipfile
from pathlib import Path

from app.core.config import Settings
from app.core.errors import UploadTooLargeError, UploadValidationError

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
ACCEPTED_CONTENT_TYPES = {
    XLSX_CONTENT_TYPE,
    "application/octet-stream",
    "application/zip",
}
CLEAN_FILENAME_RE = re.compile(r"[^A-Za-z0-9._ -]+")
JOB_ID_RE = re.compile(r"^[A-Za-z0-9_-]{20,64}$")

REQUIRED_PARTS = {
    "[Content_Types].xml",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
}


def sanitize_filename(name: str, max_length: int = 200) -> str:
    """Return a safe display/stored filename.

    The result is always a basename with no directory components or control
    characters. It is never used as a filesystem path.
    """

    candidate = (name or "").replace("\\", "/").split("/")[-1]
    candidate = "".join(ch for ch in candidate if ch >= " " and ch != "\x7f")
    candidate = CLEAN_FILENAME_RE.sub("_", candidate).strip()
    candidate = candidate.lstrip(".") or "workbook.xlsx"

    stem, dot, suffix = candidate.rpartition(".")
    if dot and suffix:
        suffix = f".{suffix.lower()}"
        stem = stem or "workbook"
    else:
        stem, suffix = candidate, ""

    if len(stem) + len(suffix) > max_length:
        keep = max(1, max_length - len(suffix))
        stem = stem[:keep]

    return f"{stem}{suffix}"


def validate_upload_metadata(
    filename: str | None,
    content_type: str | None,
    settings: Settings,
) -> str:
    if not filename:
        raise UploadValidationError("Choose an .xlsx workbook to upload.")
    if filename.lower().endswith(".xlsm"):
        raise UploadValidationError("Macro-enabled workbooks are not supported.")
    if not filename.lower().endswith(".xlsx"):
        raise UploadValidationError("Only .xlsx workbooks are supported.")
    if content_type and content_type.lower() not in ACCEPTED_CONTENT_TYPES:
        raise UploadValidationError("The uploaded file is not a supported workbook.")
    return sanitize_filename(filename, settings.max_filename_length)


def new_job_id() -> str:
    return secrets.token_urlsafe(24)


def validate_job_id(job_id: str) -> str:
    if not JOB_ID_RE.fullmatch(job_id or ""):
        raise UploadValidationError("Invalid job identifier.")
    return job_id


def ensure_within(path: Path, root: Path) -> Path:
    """Resolve ``path`` and ensure it stays inside ``root``."""

    resolved_root = root.resolve()
    resolved = path.resolve()
    if resolved != resolved_root and not resolved.is_relative_to(resolved_root):
        raise UploadValidationError("Invalid file location.")
    return resolved


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def validate_xlsx_package(path: Path, settings: Settings) -> None:
    """Validate a ZIP/XLSX package without opening it with openpyxl."""

    if not zipfile.is_zipfile(path):
        raise UploadValidationError("The uploaded file is not a valid .xlsx workbook.")

    try:
        with zipfile.ZipFile(path) as archive:
            infos = archive.infolist()
            names = {info.filename for info in infos}

            if len(infos) > settings.max_zip_entries:
                raise UploadValidationError("The workbook contains too many package parts.")
            if not REQUIRED_PARTS.issubset(names):
                raise UploadValidationError("The uploaded file is not a valid .xlsx workbook.")
            if "xl/vbaProject.bin" in names:
                raise UploadValidationError("Macro-enabled workbooks are not supported.")

            total_uncompressed = 0
            for info in infos:
                if info.is_dir():
                    continue
                total_uncompressed += info.file_size
                if total_uncompressed > settings.max_zip_uncompressed_bytes:
                    raise UploadTooLargeError(
                        "The workbook expands beyond the supported size limit."
                    )
                if info.compress_size > 0 and info.filename.endswith((".xml", ".rels")):
                    ratio = info.file_size / info.compress_size
                    if ratio > 2000 and info.file_size > 10 * 1024 * 1024:
                        raise UploadValidationError(
                            "The uploaded workbook failed package safety checks."
                        )

            content_types = archive.read("[Content_Types].xml").decode(
                "utf-8", errors="ignore"
            )
            if "spreadsheetml" not in content_types:
                raise UploadValidationError("The uploaded file is not an Excel workbook.")
    except zipfile.BadZipFile as exc:
        raise UploadValidationError(
            "The uploaded file is not a valid .xlsx workbook."
        ) from exc
