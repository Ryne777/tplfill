"""Tests for tplfill.docx: placeholder extraction and replacement.

Fixtures are minimal .docx archives built in memory: a ZIP with
[Content_Types].xml and word/document.xml.
"""

from __future__ import annotations

import io
import zipfile
import xml.etree.ElementTree as ET
import zlib

import pytest

from tplfill.docx import DocxError, extract_placeholders, fill, text_blocks

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_DOCUMENT_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Счёт: </w:t></w:r><w:r><w:t>{{сумма}}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Отчёт от {{</w:t></w:r><w:r><w:t>дата}}</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{сумма}} и {{дата}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  </w:body>
</w:document>
"""


def make_docx(document_xml: str = _DOCUMENT_XML, extra_parts: dict[str, bytes | str] | None = None) -> bytes:
    """Build a minimal readable .docx archive in memory."""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("word/document.xml", document_xml)
        for name, payload in (extra_parts or {}).items():
            archive.writestr(name, payload)
    return out.getvalue()


def _minimal_document(body: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}</w:body></w:document>"
    )


def _document_xml(docx_bytes: bytes) -> bytes:
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as archive:
        return archive.read("word/document.xml")


def _joined_text(docx_bytes: bytes) -> str:
    root = ET.fromstring(_document_xml(docx_bytes))
    return "".join(node.text or "" for node in root.iter(f"{{{_W_NS}}}t"))


def test_extract_finds_whole_and_split_placeholders():
    assert extract_placeholders(make_docx()) == {"сумма", "дата"}


def test_fill_replaces_in_every_paragraph():
    result = fill(make_docx(), {"сумма": "100", "дата": "27.11.2026"})
    text = _joined_text(result)
    assert "Счёт: 100" in text
    assert "Отчёт от 27.11.2026" in text
    assert "{{" not in text and "}}" not in text


def test_fill_merges_split_placeholder_into_its_first_run():
    result = fill(make_docx(), {"сумма": "100", "дата": "27.11.2026"})
    root = ET.fromstring(_document_xml(result))
    paragraphs = list(root.iter(f"{{{_W_NS}}}p"))
    runs = [node.text or "" for node in paragraphs[1].iter(f"{{{_W_NS}}}t")]
    assert runs == ["Отчёт от 27.11.2026", ""]


def test_fill_keeps_unknown_fields():
    result = fill(make_docx(), {"сумма": "5"})
    assert extract_placeholders(result) == {"дата"}
    assert "Отчёт от {{дата}}" in _joined_text(result)


def test_fill_without_matches_returns_original_bytes():
    data = make_docx()
    assert fill(data, {}) is data


def test_fill_produces_readable_zip():
    result = fill(make_docx(), {"сумма": "1", "дата": "2"})
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        assert "word/document.xml" in archive.namelist()
        ET.fromstring(archive.read("word/document.xml"))


def test_fill_rejects_garbage_bytes():
    with pytest.raises(DocxError):
        fill(b"not a zip at all", {})


def test_extract_rejects_zip_without_document():
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("readme.txt", "hi")
    with pytest.raises(DocxError):
        extract_placeholders(out.getvalue())


def test_fill_replaces_multiple_placeholders_in_one_node():
    xml = _minimal_document('<w:p><w:r><w:t>{{a}} и {{b}} и {{a}}</w:t></w:r></w:p>')
    result = fill(make_docx(xml), {"a": "1", "b": "2"})
    assert _joined_text(result) == "1 и 2 и 1"


def test_fill_covers_header_parts():
    data = make_docx(
        _minimal_document('<w:p><w:r><w:t>{{орган}}</w:t></w:r></w:p>'),
        extra_parts={"word/header1.xml": _minimal_document('<w:p><w:r><w:t>Шапка: {{орган}}</w:t></w:r></w:p>')},
    )
    assert extract_placeholders(data) == {"орган"}
    result = fill(data, {"орган": "Москва"})
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        assert "Шапка: Москва" in archive.read("word/header1.xml").decode("utf-8")


def test_fill_preserves_other_zip_entries():
    data = make_docx(
        _minimal_document('<w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>'),
        extra_parts={"custom/extra.txt": b"keep me"},
    )
    result = fill(data, {"a": "1"})
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        assert archive.read("custom/extra.txt") == b"keep me"


def test_text_blocks_returns_paragraphs_and_part_names():
    data = make_docx(
        _minimal_document(
            '<w:p><w:r><w:t>Первый</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>{{имя}}</w:t></w:r></w:p>'
        ),
        extra_parts={
            "word/header1.xml": _minimal_document(
                '<w:p><w:r><w:t>Шапка {{орган}}</w:t></w:r></w:p>'
            )
        },
    )
    blocks = text_blocks(data)
    assert ("word/document.xml", "Первый") in blocks
    assert ("word/document.xml", "{{имя}}") in blocks
    assert ("word/header1.xml", "Шапка {{орган}}") in blocks


def test_text_blocks_skips_empty_paragraphs():
    data = make_docx(
        _minimal_document(
            '<w:p><w:r><w:t> </w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Текст</w:t></w:r></w:p>'
        )
    )
    assert text_blocks(data) == [("word/document.xml", "Текст")]


def test_text_blocks_rejects_garbage_bytes():
    with pytest.raises(DocxError):
        text_blocks(b"not a zip")


def _zip_with_document(payload: bytes) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("word/document.xml", payload)
    return out.getvalue()


def test_reads_utf16_document():
    document = (
        '<?xml version="1.0" encoding="UTF-16"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body><w:p><w:r><w:t>Привет, {{имя}}!</w:t></w:r></w:p></w:body></w:document>"
    )
    data = _zip_with_document(document.encode("utf-16"))
    assert extract_placeholders(data) == {"имя"}
    assert text_blocks(data) == [("word/document.xml", "Привет, {{имя}}!")]
    assert "Привет, Аня!" in _joined_text(fill(data, {"имя": "Аня"}))


def test_rejects_invalid_utf8_document():
    with pytest.raises(DocxError):
        extract_placeholders(_zip_with_document(b"\x80"))


@pytest.mark.parametrize(
    "error",
    [RuntimeError("encrypted"), EOFError("truncated"), zlib.error("bad deflate")],
    ids=["encrypted", "truncated", "deflate"],
)
def test_zip_read_errors_are_wrapped(monkeypatch, error):
    data = _zip_with_document(_DOCUMENT_XML.encode("utf-8"))

    def boom(self, name):
        raise error

    monkeypatch.setattr(zipfile.ZipFile, "read", boom)
    with pytest.raises(DocxError):
        text_blocks(data)
