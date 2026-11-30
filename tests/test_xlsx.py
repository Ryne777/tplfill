"""Tests for tplfill.xlsx: placeholder extraction and replacement.

Fixtures are minimal .xlsx archives built in memory: a ZIP with
xl/workbook.xml, xl/sharedStrings.xml and xl/worksheets/sheet1.xml.
"""

from __future__ import annotations

import io
import zipfile
import xml.etree.ElementTree as ET

import pytest

from tplfill.xlsx import XlsxError, extract_placeholders, fill

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_SST_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<sst xmlns="{_NS}" count="2" uniqueCount="2">'
    "<si><t>Счёт на {{сумма}}</t></si>"
    "<si><r><rPr><b/></rPr><t>Отчёт от {{</t></r><r><t>дата}}</t></r></si>"
    "</sst>"
)

_SHEET1_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<worksheet xmlns="{_NS}">'
    "  <sheetData>"
    '    <row r="1">'
    '      <c r="A1" t="s"><v>0</v></c>'
    '      <c r="A2" t="inlineStr"><is><t>Линейка {{линейка}}</t></is></c>'
    "    </row>"
    "  </sheetData>"
    "</worksheet>"
)

_WORKBOOK_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{_NS}" xmlns:r="{_RNS}">
  <sheets><sheet name="L1" sheetId="1" r:id="rId1"/></sheets>
</workbook>
"""


def make_xlsx(extra_parts: dict[str, str | bytes] | None = None) -> bytes:
    """Build a minimal readable .xlsx archive in memory."""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="xml" ContentType="application/xml"/>'
        "</Types>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("xl/workbook.xml", _WORKBOOK_XML)
        archive.writestr("xl/sharedStrings.xml", _SST_XML)
        archive.writestr("xl/worksheets/sheet1.xml", _SHEET1_XML)
        for name, payload in (extra_parts or {}).items():
            archive.writestr(name, payload)
    return out.getvalue()


def _part(xlsx_bytes: bytes, name: str) -> bytes:
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as archive:
        return archive.read(name)


def _texts(root: ET.Element) -> list[str]:
    return [node.text or "" for node in root.iter(f"{{{_NS}}}t")]


def test_extract_finds_shared_and_inline_placeholders():
    assert extract_placeholders(make_xlsx()) == {"сумма", "дата", "линейка"}


def test_fill_replaces_shared_string():
    result = fill(make_xlsx(), {"сумма": "100", "дата": "27.11.2026", "линейка": "X"})
    sst = ET.fromstring(_part(result, "xl/sharedStrings.xml"))
    entries = sst.findall(f"{{{_NS}}}si")
    assert _texts(entries[0]) == ["Счёт на 100"]


def test_fill_merges_rich_split_into_first_run():
    result = fill(make_xlsx(), {"сумма": "100", "дата": "27.11.2026", "линейка": "X"})
    sst = ET.fromstring(_part(result, "xl/sharedStrings.xml"))
    entries = sst.findall(f"{{{_NS}}}si")
    assert _texts(entries[1]) == ["Отчёт от 27.11.2026", ""]


def test_fill_replaces_inline_string():
    result = fill(make_xlsx(), {"сумма": "100", "дата": "27.11.2026", "линейка": "X"})
    sheet = ET.fromstring(_part(result, "xl/worksheets/sheet1.xml"))
    assert _texts(sheet.find(f"{{{_NS}}}sheetData/{{{_NS}}}row/{{{_NS}}}c[@r='A2']/{{{_NS}}}is/{{{_NS}}}t")) == ["Линейка X"]


def test_fill_keeps_unknown_fields():
    result = fill(make_xlsx(), {"сумма": "5"})
    assert extract_placeholders(result) == {"дата", "линейка"}


def test_fill_without_matches_returns_original_bytes():
    data = make_xlsx()
    assert fill(data, {}) is data


def test_fill_preserves_other_zip_entries():
    data = make_xlsx(extra_parts={"custom/extra.txt": b"keep me"})
    result = fill(data, {"сумма": "1", "дата": "2", "линейка": "3"})
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        assert archive.read("custom/extra.txt") == b"keep me"


def test_fill_rejects_garbage_bytes():
    with pytest.raises(XlsxError):
        fill(b"not a zip at all", {})


def test_extract_rejects_zip_without_workbook():
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("readme.txt", "hi")
    with pytest.raises(XlsxError):
        extract_placeholders(out.getvalue())
