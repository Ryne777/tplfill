"""Display-free tests for tplfill.gui helpers (naming, format dispatch).

The App class itself needs a display and is exercised manually; only the
pure helpers are covered here.
"""

from __future__ import annotations

import io
import tkinter as tk
import zipfile
from datetime import datetime
from pathlib import Path

import pytest

from tplfill import gui


@pytest.fixture
def root():
    try:
        window = tk.Tk()
    except tk.TclError:
        pytest.skip("no display available")
    yield window
    window.destroy()


def _make_app(root, tmp_path, settings=None):
    return gui.App(
        root,
        settings=settings if settings is not None else gui.Settings(),
        settings_path=tmp_path / "settings.json",
    )


def _add_via_dialog(app, monkeypatch, *paths):
    monkeypatch.setattr(
        tk.filedialog, "askopenfilenames", lambda **_: [str(path) for path in paths]
    )
    app.add_files()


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


def test_expand_paths_filters_templates_without_recursing(tmp_path):
    folder = tmp_path / "templates"
    folder.mkdir()
    a = folder / "a.docx"
    a.write_bytes(b"x")
    b = folder / "b.XLSX"
    b.write_bytes(b"x")
    (folder / "notes.txt").write_text("x", encoding="utf-8")
    nested = folder / "nested"
    nested.mkdir()
    (nested / "c.docx").write_bytes(b"x")

    assert gui.expand_paths([folder]) == [a, b]
    direct = folder / "notes.txt"
    assert gui.expand_paths([direct]) == [direct]


def test_app_adds_removes_and_rebuilds_fields(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    b = tmp_path / "b.xlsx"
    b.write_bytes(_xlsx_bytes())

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a, b)

    assert [item.path.name for item in app.session.files] == ["a.docx", "b.xlsx"]
    assert app.file_list.size() == 2
    assert set(app.field_entries) == {"имя", "сумма"}

    app.field_entries["имя"].insert(0, "Аня")
    app.file_list.selection_set(0)
    app.remove_selected()

    assert [item.path.name for item in app.session.files] == ["b.xlsx"]
    assert app.file_list.size() == 1
    assert set(app.field_entries) == {"сумма"}


def test_app_adds_folder_and_uses_fallback_button(root, tmp_path, monkeypatch):
    folder = tmp_path / "templates"
    folder.mkdir()
    (folder / "a.docx").write_bytes(_docx_bytes())
    (folder / "b.xlsx").write_bytes(_xlsx_bytes())
    (folder / "notes.txt").write_text("x", encoding="utf-8")
    nested = folder / "nested"
    nested.mkdir()
    (nested / "c.docx").write_bytes(_docx_bytes())

    app = _make_app(root, tmp_path)
    assert app.dnd_available is False
    assert app.add_folder_button is not None

    monkeypatch.setattr(tk.filedialog, "askdirectory", lambda **_: str(folder))
    app.add_folder()

    assert [item.path.name for item in app.session.files] == ["a.docx", "b.xlsx"]


def test_app_highlights_empty_fields_and_updates_counter(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)

    entry = app.field_entries["имя"]
    assert app.empty_counter.cget("text") == "Заполнено 0 из 1"
    assert entry.cget("bg") == "#ffe0e0"

    entry.insert(0, "Аня")
    app._update_empty_state()
    assert app.empty_counter.cget("text") == "Заполнено 1 из 1"
    assert entry.cget("bg") == "white"

    entry.delete(0, "end")
    app._update_empty_state()
    assert entry.cget("bg") == "#ffe0e0"


def test_app_saves_and_reports(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    reports = []
    monkeypatch.setattr(
        gui,
        "ReportWindow",
        lambda master, report, settings, callback: reports.append(report),
    )
    monkeypatch.setattr(
        tk.messagebox,
        "askyesno",
        lambda *args, **kwargs: pytest.fail("a filled form must not ask"),
    )

    app.fill_and_save()

    target = out / "a.docx"
    assert target.exists()
    with zipfile.ZipFile(io.BytesIO(target.read_bytes())) as archive:
        assert "Аня" in archive.read("word/document.xml").decode("utf-8")
    assert len(reports) == 1
    assert reports[0].saved_count == 1
    assert app.status.cget("text") == "Сохранено: 1, пропущено: 0, ошибок: 0"


def test_app_cancels_when_empty_fields_not_confirmed(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")

    monkeypatch.setattr(tk.messagebox, "askyesno", lambda *args, **kwargs: False)
    monkeypatch.setattr(gui, "ReportWindow", lambda *args, **kwargs: pytest.fail("no report"))

    app.fill_and_save()

    assert not (out / "a.docx").exists()
    assert app.status.cget("text") == "Сохранение отменено"


def test_app_saves_empty_value_after_confirmation(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")

    reports = []
    monkeypatch.setattr(
        gui,
        "ReportWindow",
        lambda master, report, settings, callback: reports.append(report),
    )
    monkeypatch.setattr(tk.messagebox, "askyesno", lambda *args, **kwargs: True)

    app.fill_and_save()

    target = out / "a.docx"
    with zipfile.ZipFile(io.BytesIO(target.read_bytes())) as archive:
        document = archive.read("word/document.xml").decode("utf-8")
    assert "Привет, !" in document
    assert "{{" not in document
    assert reports[0].saved_count == 1


def test_app_skips_existing_target(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()
    existing = out / "a.docx"
    existing.write_bytes(b"old")

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    reports = []
    monkeypatch.setattr(
        gui,
        "ReportWindow",
        lambda master, report, settings, callback: reports.append(report),
    )
    monkeypatch.setattr(tk.messagebox, "askyesnocancel", lambda *args, **kwargs: False)
    monkeypatch.setattr(
        tk.messagebox,
        "askyesno",
        lambda *args, **kwargs: pytest.fail("a filled form must not ask"),
    )

    app.fill_and_save()

    assert existing.read_bytes() == b"old"
    assert reports[0].skipped_count == 1
    assert app.status.cget("text") == "Сохранено: 0, пропущено: 1, ошибок: 0"


def test_app_cancels_on_existing_collision(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()
    existing = out / "a.docx"
    existing.write_bytes(b"old")

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    monkeypatch.setattr(tk.messagebox, "askyesnocancel", lambda *args, **kwargs: None)
    monkeypatch.setattr(gui, "ReportWindow", lambda *args, **kwargs: pytest.fail("no report"))

    app.fill_and_save()

    assert existing.read_bytes() == b"old"
    assert app.status.cget("text") == "Сохранение отменено"


def test_app_overwrites_existing_target(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()
    existing = out / "a.docx"
    existing.write_bytes(b"old")

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    reports = []
    monkeypatch.setattr(
        gui,
        "ReportWindow",
        lambda master, report, settings, callback: reports.append(report),
    )
    monkeypatch.setattr(tk.messagebox, "askyesnocancel", lambda *args, **kwargs: True)

    app.fill_and_save()

    assert existing.read_bytes() != b"old"
    with zipfile.ZipFile(io.BytesIO(existing.read_bytes())) as archive:
        assert "Аня" in archive.read("word/document.xml").decode("utf-8")
    assert reports[0].saved_count == 1


def test_app_passes_confirmed_targets_to_save(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()
    existing = out / "a.docx"
    existing.write_bytes(b"old")

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    captured = {}
    real_save = app.session.save

    def spy(plan, *, overwrite, skip_existing, existing_targets=None):
        captured["overwrite"] = overwrite
        captured["existing"] = existing_targets
        return real_save(
            plan,
            overwrite=overwrite,
            skip_existing=skip_existing,
            existing_targets=existing_targets,
        )

    monkeypatch.setattr(app.session, "save", spy)
    monkeypatch.setattr(tk.messagebox, "askyesnocancel", lambda *args, **kwargs: True)
    monkeypatch.setattr(gui, "ReportWindow", lambda *args, **kwargs: None)

    app.fill_and_save()

    assert captured["overwrite"] is True
    assert existing in captured["existing"]


def test_app_shows_name_mask_errors(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{неизвестно}")
    app.field_entries["имя"].insert(0, "Аня")

    errors = []
    monkeypatch.setattr(
        tk.messagebox,
        "showerror",
        lambda title, message, **kwargs: errors.append((title, message)),
    )
    monkeypatch.setattr(gui, "ReportWindow", lambda *args, **kwargs: pytest.fail("no save"))

    app.fill_and_save()

    assert errors
    assert "неизвестный токен" in errors[0][1]
    assert not (out / "a.docx").exists()
    assert "Ошибки (1)" in app.status.cget("text")


def test_app_preview_uses_values_and_future_target(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    previews = []
    monkeypatch.setattr(
        gui,
        "PreviewWindow",
        lambda master, items: previews.extend(items),
    )

    app.show_preview()

    assert len(previews) == 1
    assert previews[0].target == out / "a.docx"
    assert any("Привет, Аня!" in block.text for block in previews[0].blocks)
    assert app.status.cget("text") == "Предпросмотр: 1"


def test_app_persists_settings(root, tmp_path):
    path = tmp_path / "settings.json"
    app = gui.App(root, settings=gui.Settings(), settings_path=path)

    app.output_var.set(str(tmp_path / "out"))
    app.mask_var.set("{поле:имя}")
    app._apply_settings_from_ui()

    loaded = gui.load_settings(path)
    assert loaded.output_dir == str(tmp_path / "out")
    assert loaded.name_mask == "{поле:имя}"

    app._on_hide_success_changed(True)
    assert gui.load_settings(path).hide_success_report is True

    app.mask_var.set("")
    app._apply_settings_from_ui()
    assert app.mask_var.get() == gui.DEFAULT_NAME_MASK
    assert gui.load_settings(path).name_mask == gui.DEFAULT_NAME_MASK


def test_app_handles_dropped_files(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    app = _make_app(root, tmp_path)

    event = type("Event", (), {"data": "{" + str(a) + "}"})()
    app._on_drop(event)

    assert [item.path.name for item in app.session.files] == ["a.docx"]
    assert app.status.cget("text") == "Добавлено: 1"


def test_app_does_not_overwrite_target_created_after_plan(root, tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    out = tmp_path / "out"
    out.mkdir()

    app = _make_app(root, tmp_path)
    _add_via_dialog(app, monkeypatch, a)
    app.output_var.set(str(out))
    app.mask_var.set("{шаблон}")
    app.field_entries["имя"].insert(0, "Аня")

    real_save = app.session.save

    def racing_save(plan, *, overwrite, skip_existing, existing_targets=None):
        plan.targets[0].write_bytes(b"appeared later")
        return real_save(
            plan,
            overwrite=overwrite,
            skip_existing=skip_existing,
            existing_targets=existing_targets,
        )

    reports = []
    monkeypatch.setattr(app.session, "save", racing_save)
    monkeypatch.setattr(
        gui,
        "ReportWindow",
        lambda master, report, settings, callback: reports.append(report),
    )
    monkeypatch.setattr(
        tk.messagebox,
        "askyesnocancel",
        lambda *args, **kwargs: pytest.fail("target did not exist at plan time"),
    )
    monkeypatch.setattr(
        tk.messagebox,
        "askyesno",
        lambda *args, **kwargs: pytest.fail("a filled form must not ask"),
    )

    app.fill_and_save()

    target = out / "a.docx"
    assert target.read_bytes() == b"appeared later"
    assert reports[0].failed_count == 1
    assert "уже существует" in reports[0].results[0].error


def test_create_root_returns_tk():
    root, dnd_available = gui._create_root()
    try:
        assert isinstance(root, tk.Tk)
        assert isinstance(dnd_available, bool)
    finally:
        root.destroy()


def test_main_starts_app_and_mainloop(monkeypatch):
    class FakeRoot:
        def __init__(self):
            self.mainloop_called = False

        def mainloop(self):
            self.mainloop_called = True

    root = FakeRoot()
    seen = {}

    class FakeApp:
        def __init__(self, master, dnd_available=False):
            seen["master"] = master
            seen["dnd"] = dnd_available

    monkeypatch.setattr(gui, "_create_root", lambda: (root, False))
    monkeypatch.setattr(gui, "App", FakeApp)
    gui.main()
    assert seen == {"master": root, "dnd": False}
    assert root.mainloop_called


def test_preview_window_constructs(root, tmp_path):
    from tplfill.preview import FilePreview, PreviewBlock

    preview = FilePreview(
        tmp_path / "a.docx",
        tmp_path / "out.docx",
        None,
        [PreviewBlock("word/document.xml", "Текст")],
    )
    window = gui.PreviewWindow(root, [preview])
    try:
        root.update()
        assert window.winfo_exists()
    finally:
        window.destroy()


def test_report_window_constructs(root, tmp_path):
    from tplfill.session import SaveReport, SaveResult
    from tplfill.settings import Settings

    report = SaveReport(
        [SaveResult(tmp_path / "a.docx", tmp_path / "out.docx", "saved")],
        tmp_path,
    )
    window = gui.ReportWindow(root, report, Settings(), lambda value: None)
    try:
        root.update()
        assert window.winfo_exists()
    finally:
        window.destroy()


def test_app_registers_dnd_when_available(tmp_path):
    try:
        root, dnd_available = gui._create_root()
    except tk.TclError:
        pytest.skip("no display available")
    try:
        if gui.TkinterDnD is None:
            pytest.skip("tkinterdnd2 is not installed")
        assert dnd_available, "tkinterdnd2 is installed but tkdnd failed to load"
        from tplfill.settings import Settings

        app = gui.App(
            root,
            dnd_available=True,
            settings=Settings(),
            settings_path=tmp_path / "settings.json",
        )
        assert app.dnd_available
    finally:
        root.destroy()


def test_on_drop_adds_dropped_files(root, tmp_path):
    a = tmp_path / "a.docx"
    a.write_bytes(_docx_bytes())
    b = tmp_path / "sub" / "b.xlsx"
    b.parent.mkdir()
    b.write_bytes(_xlsx_bytes())

    app = _make_app(root, tmp_path)

    class Event:
        data = f"{{{a}}} {{{b}}}"

    app._on_drop(Event())

    assert [item.path for item in app.session.files] == [a, b]


def test_on_close_saves_settings_and_destroys(root, tmp_path, monkeypatch):
    app = _make_app(root, tmp_path)
    destroyed = []
    monkeypatch.setattr(root, "destroy", lambda: destroyed.append(True))

    app.output_var.set(str(tmp_path / "out"))
    app.mask_var.set("{шаблон}-{поле:имя}")
    app._on_close()

    assert destroyed == [True]
    settings = gui.load_settings(tmp_path / "settings.json")
    assert settings.output_dir == str(tmp_path / "out")
    assert settings.name_mask == "{шаблон}-{поле:имя}"


def _label_texts(widget) -> list[str]:
    texts: list[str] = []
    for child in widget.winfo_children():
        if isinstance(child, tk.Label):
            texts.append(child.cget("text"))
        texts.extend(_label_texts(child))
    return texts


def test_preview_window_shows_target_even_with_error(root, tmp_path):
    from tplfill.preview import FilePreview

    target = tmp_path / "out.docx"
    preview = FilePreview(
        tmp_path / "a.docx",
        target,
        f"Папка результатов не существует: {tmp_path / 'missing'}",
        [],
    )
    window = gui.PreviewWindow(root, [preview])
    try:
        root.update()
        texts = "\n".join(_label_texts(window))
        assert str(target) in texts
        assert "не существует" in texts
        assert "Имя результата" in texts
    finally:
        window.destroy()
