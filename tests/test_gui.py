"""Display-free tests for tplfill.gui helpers (naming, format dispatch).

The App class itself needs a display and is exercised manually; only the
pure helpers are covered here.
"""

from __future__ import annotations

import io
import zipfile
from datetime import datetime
from pathlib import Path

import pytest

from tplfill import gui


def _docx_bytes() -> bytes:
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body><w:p><w:r><w:t>Привет, {{имя}}!</w:t></w:r></w:p></w:body></w:document>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("word/document.xml", document)
    return out.getvalue()


def _xlsx_bytes() -> bytes:
    sst = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<si><t>Итого: {{сумма}}</t></si></sst>"
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheets/></workbook>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/sharedStrings.xml", sst)
    return out.getvalue()


def test_extract_fields_docx(tmp_path):
    path = tmp_path / "doc.docx"
    data = _docx_bytes()
    assert gui.extract_fields(path, data) == {"имя"}


def test_extract_fields_xlsx(tmp_path):
    path = tmp_path / "book.xlsx"
    data = _xlsx_bytes()
    assert gui.extract_fields(path, data) == {"сумма"}


def test_extract_fields_unsupported_suffix(tmp_path):
    path = tmp_path / "notes.txt"
    path.write_text("hello")
    with pytest.raises(gui.TemplateError):
        gui.extract_fields(path, path.read_bytes())


def test_fill_file_docx(tmp_path):
    path = tmp_path / "doc.docx"
    out = gui.fill_file(path, _docx_bytes(), {"имя": "Аня"})
    with zipfile.ZipFile(io.BytesIO(out)) as archive:
        document = archive.read("word/document.xml").decode("utf-8")
    assert "Аня" in document


def test_fill_file_unsupported_suffix(tmp_path):
    path = tmp_path / "notes.txt"
    with pytest.raises(gui.TemplateError):
        gui.fill_file(path, b"", {})


def test_output_name_for():
    path = Path(r"C:\templates\Отчёт.docx")
    out = gui.output_name_for(path, datetime(2026, 11, 27, 14, 30))
    assert out.name == "Отчёт_2026-11-27_14-30.docx"
    assert out.parent == path.parent


def test_output_name_for_keeps_source_folder():
    path = Path(r"C:\templates\Счёт.xlsx")
    out = gui.output_name_for(path, datetime(2026, 1, 2, 3, 4))
    assert str(out) == r"C:\templates\Счёт_2026-01-02_03-04.xlsx"


def test_temp_file_for_sits_next_to_target():
    target = Path(r"C:\templates\Счёт_2026-01-02_03-04.xlsx")
    assert gui.temp_file_for(target) == Path(r"C:\templates\.Счёт_2026-01-02_03-04.xlsx.tmp")


def test_save_atomically_writes_and_cleans_temp(tmp_path):
    target = tmp_path / "out.docx"
    gui.save_atomically(target, b"payload")
    assert target.read_bytes() == b"payload"
    assert list(tmp_path.iterdir()) == [target]


def test_save_atomically_overwrites_existing(tmp_path):
    target = tmp_path / "out.xlsx"
    target.write_bytes(b"old")
    gui.save_atomically(target, b"new")
    assert target.read_bytes() == b"new"
    assert list(tmp_path.iterdir()) == [target]


def test_save_atomically_raises_and_leaves_no_temp(tmp_path):
    missing_dir = tmp_path / "no_such_dir"
    with pytest.raises(OSError):
        gui.save_atomically(missing_dir / "out.docx", b"x")
    assert not missing_dir.exists()


def test_summarize_errors_empty():
    assert gui.summarize_errors([]) == ""


def test_summarize_errors_formats_lines():
    text = gui.summarize_errors(["a.docx: broken zip", "b.xlsx: locked"])
    assert "Ошибки (2)" in text
    assert "1. a.docx: broken zip" in text
    assert "2. b.xlsx: locked" in text


def test_app_layout_templates_pinned_to_bottom(tmp_path, monkeypatch):
    """Field form expands over free space; its scrollbar hugs the list;
    templates and status are pinned to the bottom. Skipped when no display."""
    import tkinter as tk

    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display available")
    try:
        a = tmp_path / "a.docx"
        a.write_bytes(_docx_bytes())
        b = tmp_path / "b.xlsx"
        b.write_bytes(_xlsx_bytes())
        monkeypatch.setattr(tk.filedialog, "askopenfilenames", lambda **_: [str(a), str(b)])
        app = gui.App(root)
        app.add_files()
        root.update()  # full geometry pass, not just idle tasks
        canvas_y = app.fields_canvas.winfo_rooty()
        list_y = app.file_list.winfo_rooty()
        status_y = app.status.winfo_rooty()
        if canvas_y == list_y == status_y:
            pytest.skip("window not mapped: geometry not computed")
        # Absolute screen coordinates (widgets live in different parents).
        assert canvas_y < list_y < status_y
        # Same parent (container): the scrollbar hugs the canvas right edge.
        assert app.fields_scrollbar.winfo_x() >= app.fields_canvas.winfo_x() + app.fields_canvas.winfo_width() - 1
        assert abs(app.fields_scrollbar.winfo_y() - app.fields_canvas.winfo_y()) <= 1
    finally:
        root.destroy()
