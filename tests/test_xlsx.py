"""Tests for tplfill.xlsx: placeholder extraction and replacement.

Fixtures are minimal .xlsx archives built in memory: a ZIP with
xl/workbook.xml, xl/sharedStrings.xml and xl/worksheets/sheet1.xml.
"""

from __future__ import annotations

import io
import zipfile
import xml.etree.ElementTree as ET
import zlib

import pytest

from tplfill.xlsx import XlsxError, extract_placeholders, fill, text_blocks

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

_RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
    'Target="worksheets/sheet1.xml"/>'
    "</Relationships>"
)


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


def test_text_blocks_resolves_sheet_name_and_cell_addresses():
    data = make_xlsx(extra_parts={"xl/_rels/workbook.xml.rels": _RELS_XML})
    blocks = text_blocks(data)
    assert ("L1", "A1", "Счёт на {{сумма}}") in blocks
    assert ("L1", "A2", "Линейка {{линейка}}") in blocks


def test_text_blocks_falls_back_to_sheet_order_without_rels():
    blocks = text_blocks(make_xlsx())
    assert blocks
    assert blocks[0][0] == "L1"


def test_text_blocks_rejects_garbage_bytes():
    with pytest.raises(XlsxError):
        text_blocks(b"not a zip")


def _utf16_sst() -> bytes:
    xml = (
        '<?xml version="1.0" encoding="UTF-16"?>'
        f'<sst xmlns="{_NS}" count="1" uniqueCount="1">'
        "<si><t>Счёт на {{сумма}}</t></si>"
        "</sst>"
    )
    return xml.encode("utf-16")


def test_reads_utf16_shared_strings():
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("xl/workbook.xml", _WORKBOOK_XML)
        archive.writestr("xl/sharedStrings.xml", _utf16_sst())
        archive.writestr("xl/worksheets/sheet1.xml", _SHEET1_XML)
    data = out.getvalue()

    assert extract_placeholders(data) == {"сумма", "линейка"}
    blocks = text_blocks(data)
    assert ("L1", "A1", "Счёт на {{сумма}}") in blocks
    assert ("L1", "A2", "Линейка {{линейка}}") in blocks

    result = fill(data, {"сумма": "100", "линейка": "мм"})
    assert extract_placeholders(result) == set()


def test_fill_rejects_corrupt_styles_part():
    styles = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<styleSheet xmlns="{_NS}"><cellXfs><xf/></cellXfs></styleSheet>'
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as archive:
        archive.writestr("xl/workbook.xml", _WORKBOOK_XML)
        archive.writestr("xl/sharedStrings.xml", _SST_XML)
        archive.writestr("xl/worksheets/sheet1.xml", _SHEET1_XML)
        archive.writestr("xl/styles.xml", styles)
    data = bytearray(out.getvalue())

    payload = styles.encode("utf-8")
    offset = bytes(data).find(payload)
    assert offset > 0
    data[offset] ^= 0xFF

    with pytest.raises(XlsxError):
        fill(bytes(data), {"сумма": "1"})


def test_fill_copies_font_from_neighbouring_cell():
    styles = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<styleSheet xmlns="{_NS}">'
        '<fonts count="2"><font><sz val="11"/></font><font><b/></font></fonts>'
        '<cellXfs count="2"><xf fontId="0"/><xf fontId="1"/></cellXfs>'
        "</styleSheet>"
    )
    sheet = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<worksheet xmlns="{_NS}"><sheetData>'
        '<row r="1">'
        '<c r="A1" t="inlineStr"><is><t>Подпись</t></is></c>'
        '<c r="B1" s="1" t="inlineStr"><is><t>{{имя}}</t></is></c>'
        "</row></sheetData></worksheet>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("xl/workbook.xml", _WORKBOOK_XML)
        archive.writestr("xl/worksheets/sheet1.xml", sheet)
        archive.writestr("xl/styles.xml", styles)

    result = fill(out.getvalue(), {"имя": "Аня"})
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        style_root = ET.fromstring(archive.read("xl/styles.xml"))
        xfs = style_root.find(f"{{{_NS}}}cellXfs").findall(f"{{{_NS}}}xf")
        sheet_root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))

    assert len(xfs) == 3
    assert xfs[-1].get("fontId") == "0"
    assert xfs[-1].get("applyFont") == "1"
    cells = {cell.get("r"): cell for cell in sheet_root.iter(f"{{{_NS}}}c")}
    assert cells["B1"].get("s") == "2"
    assert "Аня" in "".join(
        node.text or "" for node in cells["B1"].iter(f"{{{_NS}}}t")
    )


def test_text_blocks_decodes_non_utf8_workbook():
    workbook = (
        '<?xml version="1.0" encoding = "windows-1251"?>'
        f'<workbook xmlns="{_NS}" xmlns:r="{_RNS}">'
        '<sheets><sheet name="Лист" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    ).encode("windows-1251")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/sharedStrings.xml", _SST_XML)
        archive.writestr("xl/worksheets/sheet1.xml", _SHEET1_XML)

    blocks = text_blocks(out.getvalue())
    assert ("Лист", "A1", "Счёт на {{сумма}}") in blocks
    assert ("Лист", "A2", "Линейка {{линейка}}") in blocks


@pytest.mark.parametrize(
    "error",
    [RuntimeError("encrypted"), EOFError("truncated"), zlib.error("bad deflate")],
    ids=["encrypted", "truncated", "deflate"],
)
def test_zip_read_errors_are_wrapped(monkeypatch, error):
    data = make_xlsx()

    def boom(self, name):
        raise error

    monkeypatch.setattr(zipfile.ZipFile, "read", boom)
    with pytest.raises(XlsxError):
        extract_placeholders(data)
