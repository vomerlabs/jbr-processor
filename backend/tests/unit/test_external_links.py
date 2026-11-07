"""Unit tests for package-level external-link cleanup."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from app.workbook.external_links import (
    count_external_link_parts,
    strip_external_links,
)


def _package(path: Path) -> None:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types><Override PartName="/xl/externalLinks/externalLink1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.externalLink+xml"/></Types>',
        )
        archive.writestr(
            "xl/workbook.xml",
            "<workbook><externalReferences>"
            '<externalReference r:id="rId1"/>'
            "</externalReferences></workbook>",
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            "<Relationships>"
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/externalLink" '
            'Target="externalLinks/externalLink1.xml"/>'
            "</Relationships>",
        )
        archive.writestr("xl/externalLinks/externalLink1.xml", "<externalLink/>")
        archive.writestr("xl/worksheets/sheet1.xml", "<worksheet/>")
    path.write_bytes(buffer.getvalue())


def test_strip_external_links(tmp_path: Path) -> None:
    path = tmp_path / "book.xlsx"
    _package(path)
    assert count_external_link_parts(path) == 1

    removed = strip_external_links(path)

    assert removed == 1
    assert count_external_link_parts(path) == 0
    with zipfile.ZipFile(path) as archive:
        workbook_xml = archive.read("xl/workbook.xml").decode()
        rels_xml = archive.read("xl/_rels/workbook.xml.rels").decode()
        content_types = archive.read("[Content_Types].xml").decode()
        names = archive.namelist()

    assert "externalReferences" not in workbook_xml
    assert "externalLink" not in rels_xml
    assert "externalLink" not in content_types
    assert all(not name.startswith("xl/externalLinks/") for name in names)
