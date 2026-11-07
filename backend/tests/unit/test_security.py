"""Unit tests for upload safety helpers."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest

from app.core.config import Settings
from app.core.errors import UploadTooLargeError, UploadValidationError
from app.core.security import (
    ensure_within,
    new_job_id,
    sanitize_filename,
    validate_job_id,
    validate_upload_metadata,
    validate_xlsx_package,
)


@pytest.mark.parametrize(
    "raw,expected",
    [
        ("../../etc/passwd.xlsx", "passwd.xlsx"),
        ("C:\\Users\\me\\report.xlsx", "report.xlsx"),
        (".hidden.xlsx", "hidden.xlsx"),
        ("name with spaces.xlsx", "name with spaces.xlsx"),
    ],
)
def test_sanitize_filename(raw: str, expected: str) -> None:
    assert sanitize_filename(raw) == expected


def test_sanitize_filename_limits_length() -> None:
    result = sanitize_filename("a" * 500 + ".xlsx", max_length=40)
    assert len(result) <= 40
    assert result.endswith(".xlsx")


def test_filename_validation_rejects_other_types() -> None:
    settings = Settings()
    with pytest.raises(UploadValidationError):
        validate_upload_metadata("report.xls", "application/vnd.ms-excel", settings)
    with pytest.raises(UploadValidationError):
        validate_upload_metadata("report.xlsm", None, settings)
    with pytest.raises(UploadValidationError):
        validate_upload_metadata(None, None, settings)


def test_job_ids() -> None:
    job_id = new_job_id()
    assert validate_job_id(job_id) == job_id
    with pytest.raises(UploadValidationError):
        validate_job_id("../../etc/passwd")
    with pytest.raises(UploadValidationError):
        validate_job_id("short")


def test_ensure_within(tmp_path: Path) -> None:
    root = tmp_path / "root"
    root.mkdir()
    inside = root / "a.txt"
    inside.write_text("x")
    assert ensure_within(inside, root) == inside.resolve()
    with pytest.raises(UploadValidationError):
        ensure_within(tmp_path / "outside.txt", root)


def _xlsx_bytes(parts: dict[str, bytes]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return buffer.getvalue()


def test_validate_xlsx_package_rejects_non_zip(tmp_path: Path) -> None:
    path = tmp_path / "bad.xlsx"
    path.write_bytes(b"not a zip")
    with pytest.raises(UploadValidationError):
        validate_xlsx_package(path, Settings())


def test_validate_xlsx_package_requires_expected_parts(tmp_path: Path) -> None:
    path = tmp_path / "bad.xlsx"
    path.write_bytes(_xlsx_bytes({"[Content_Types].xml": b"<Types/>"}))
    with pytest.raises(UploadValidationError):
        validate_xlsx_package(path, Settings())


def test_validate_xlsx_package_rejects_macros(tmp_path: Path) -> None:
    path = tmp_path / "macro.xlsx"
    path.write_bytes(
        _xlsx_bytes(
            {
                "[Content_Types].xml": b"<Types><spreadsheetml/></Types>",
                "xl/workbook.xml": b"<workbook/>",
                "xl/_rels/workbook.xml.rels": b"<Relationships/>",
                "xl/vbaProject.bin": b"macro",
            }
        )
    )
    with pytest.raises(UploadValidationError):
        validate_xlsx_package(path, Settings())


def test_validate_xlsx_package_accepts_minimal_package(tmp_path: Path) -> None:
    path = tmp_path / "ok.xlsx"
    path.write_bytes(
        _xlsx_bytes(
            {
                "[Content_Types].xml": b"<Types><spreadsheetml/></Types>",
                "xl/workbook.xml": b"<workbook/>",
                "xl/_rels/workbook.xml.rels": b"<Relationships/>",
            }
        )
    )
    validate_xlsx_package(path, Settings())


def test_validate_xlsx_package_enforces_uncompressed_limit(tmp_path: Path) -> None:
    path = tmp_path / "big.xlsx"
    path.write_bytes(
        _xlsx_bytes(
            {
                "[Content_Types].xml": b"<Types><spreadsheetml/></Types>",
                "xl/workbook.xml": b"<workbook/>",
                "xl/_rels/workbook.xml.rels": b"<Relationships/>",
                "xl/big.bin": b"0" * (2 * 1024 * 1024),
            }
        )
    )
    with pytest.raises(UploadTooLargeError):
        validate_xlsx_package(path, Settings(max_zip_uncompressed_mb=1))
