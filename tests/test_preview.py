"""Tests for tplfill.preview: substituted text previews, no file writes."""

from __future__ import annotations

import io
import zipfile
from datetime import datetime
from pathlib import Path

from tplfill.preview import PreviewBlock, build_previews, substitute_text
from tplfill.session import Session

NOW = datetime(2026, 11, 27, 14, 30)


def _docx_bytes(text: str) -> bytes:
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("word/document.xml", document)
    return out.getvalue()


def _xlsx_bytes() -> bytes:
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{ns}" xmlns:r="{rns}">'
        '<sheets><sheet name="Лист1" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{ns}"><sheetData><row r="1">'
        '<c r="A1" t="inlineStr"><is><t>Сумма: {{сумма}}</t></is></c>'
        "</row></sheetData></worksheet>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/_rels/workbook.xml.rels", rels)
        archive.writestr("xl/worksheets/sheet1.xml", sheet)
    return out.getvalue()


def _add_docx(tmp_path: Path, text: str = "Привет, {{имя}}!") -> Path:
    path = tmp_path / "a.docx"
    path.write_bytes(_docx_bytes(text))
    return path


def test_substitute_text_replaces_known_values():
    assert substitute_text("{{a}} и {{b}}", {"a": "1"}) == "1 и {{b}}"


def test_substitute_text_marks_empty_values():
    assert substitute_text("{{a}}", {"a": "   "}) == "⟨пусто: a⟩"


def test_docx_preview_substitutes_and_targets_default_name(tmp_path):
    session = Session()
    source = _add_docx(tmp_path)
    session.add_file(source)
    session.update_values({"имя": "Аня"})
    previews = build_previews(session, NOW)
    assert len(previews) == 1
    preview = previews[0]
    assert preview.source == source
    assert preview.target == tmp_path / "a_2026-11-27_14-30.docx"
    assert preview.error is None
    assert preview.blocks == [
        PreviewBlock("word/document.xml", "Привет, Аня!")
    ]


def test_docx_preview_marks_empty_fields(tmp_path):
    session = Session()
    session.add_file(_add_docx(tmp_path, "Привет, {{имя}}!"))
    session.update_values({"имя": "  "})
    preview = build_previews(session, NOW)[0]
    assert preview.blocks[0].text == "Привет, ⟨пусто: имя⟩!"


def test_xlsx_preview_uses_sheet_and_cell_address(tmp_path):
    path = tmp_path / "book.xlsx"
    path.write_bytes(_xlsx_bytes())
    session = Session()
    session.add_file(path)
    session.update_values({"сумма": "100"})
    preview = build_previews(session, NOW)[0]
    assert preview.blocks == [PreviewBlock("Лист1!A1", "Сумма: 100")]


def test_preview_uses_custom_output_folder(tmp_path):
    out = tmp_path / "out"
    session = Session(output_dir=out)
    session.add_file(_add_docx(tmp_path))
    preview = build_previews(session, NOW)[0]
    assert preview.target == out / "a_2026-11-27_14-30.docx"


def test_preview_reports_mask_errors_but_still_shows_blocks(tmp_path):
    session = Session(name_mask="{поле:номер}")
    session.add_file(_add_docx(tmp_path))
    preview = build_previews(session, NOW)[0]
    assert preview.target is None
    assert "номер" in preview.error
    assert preview.blocks


def test_preview_no_files_is_empty():
    assert build_previews(Session(), NOW) == []


def test_preview_reports_missing_output_folder(tmp_path):
    session = Session(output_dir=tmp_path / "missing")
    session.add_file(_add_docx(tmp_path))
    preview = build_previews(session, NOW)[0]
    assert "не существует" in preview.error
    assert preview.blocks


def test_preview_reports_output_folder_that_is_a_file(tmp_path):
    output = tmp_path / "output.txt"
    output.write_text("not a folder", encoding="utf-8")
    session = Session(output_dir=output)
    session.add_file(_add_docx(tmp_path))
    preview = build_previews(session, NOW)[0]
    assert "не является папкой" in preview.error
    assert preview.blocks
