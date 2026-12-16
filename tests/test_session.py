"""Tests for tplfill.session: templates, shared values, output plans, saving."""

from __future__ import annotations

import io
import zipfile
from datetime import datetime
from pathlib import Path

import pytest

import tplfill.session as session_module
from tplfill.docx import DocxError
from tplfill.naming import DEFAULT_NAME_MASK
from tplfill.session import (
    OutputPlan,
    SaveReport,
    SaveResult,
    Session,
    TemplateError,
    extract_fields,
    fill_file,
    format_report,
    save_atomically,
    summarize_errors,
    temp_file_for,
)

NOW = datetime(2026, 11, 27, 14, 30)


def _docx_bytes(text: str = "Привет, {{имя}}!") -> bytes:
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


def _make_docx(tmp_path: Path, name: str = "a.docx", text: str = "Привет, {{имя}}!") -> Path:
    path = tmp_path / name
    path.write_bytes(_docx_bytes(text))
    return path


def _make_xlsx(tmp_path: Path, name: str = "b.xlsx") -> Path:
    path = tmp_path / name
    path.write_bytes(_xlsx_bytes())
    return path


def test_add_file_reads_and_extracts(tmp_path):
    path = _make_docx(tmp_path)
    session = Session()
    assert session.add_file(path) is True
    assert session.add_file(path) is False
    assert [item.path for item in session.files] == [path]
    assert session.files[0].fields == frozenset({"имя"})
    assert session.merged_fields() == ["имя"]


def test_add_file_rejects_unsupported_suffix(tmp_path):
    path = tmp_path / "notes.txt"
    path.write_text("hello", encoding="utf-8")
    with pytest.raises(TemplateError):
        Session().add_file(path)


def test_add_file_rejects_corrupt_docx(tmp_path):
    path = tmp_path / "broken.docx"
    path.write_bytes(b"not a zip")
    with pytest.raises(DocxError):
        Session().add_file(path)


def test_merged_fields_is_a_sorted_union(tmp_path):
    session = Session()
    session.add_file(_make_docx(tmp_path))
    session.add_file(_make_xlsx(tmp_path))
    assert session.merged_fields() == ["имя", "сумма"]


def test_remove_files(tmp_path):
    session = Session()
    first = _make_docx(tmp_path)
    second = _make_xlsx(tmp_path)
    session.add_file(first)
    session.add_file(second)
    assert session.remove([first]) == 1
    assert session.remove([first]) == 0
    assert [item.path for item in session.files] == [second]


def test_empty_fields_ignores_whitespace(tmp_path):
    session = Session()
    session.add_file(_make_docx(tmp_path))
    session.add_file(_make_xlsx(tmp_path))
    session.update_values({"имя": "Аня", "сумма": "   "})
    assert session.empty_fields() == ["сумма"]


def test_empty_fields_defaults_to_all_fields(tmp_path):
    session = Session()
    session.add_file(_make_docx(tmp_path))
    session.add_file(_make_xlsx(tmp_path))
    assert session.empty_fields() == ["имя", "сумма"]


def test_resolve_output_dir_defaults_to_first_template_folder(tmp_path):
    session = Session()
    session.add_file(_make_docx(tmp_path))
    assert session.resolve_output_dir() == tmp_path


def test_resolve_output_dir_custom(tmp_path):
    out = tmp_path / "out"
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    assert session.resolve_output_dir() == out


def test_plan_outputs_default_names(tmp_path):
    session = Session()
    session.add_file(_make_docx(tmp_path, "a.docx"))
    session.add_file(_make_xlsx(tmp_path, "b.xlsx"))
    plan = session.plan_outputs(NOW)
    assert plan.ok
    assert [target.name for target in plan.targets] == [
        "a_2026-11-27_14-30.docx",
        "b_2026-11-27_14-30.xlsx",
    ]
    assert all(target.parent == tmp_path for target in plan.targets)


def test_plan_outputs_rejects_empty_session():
    plan = Session().plan_outputs(NOW)
    assert not plan.ok
    assert plan.targets == []
    assert "Сначала добавьте файлы" in plan.errors


def test_plan_outputs_missing_output_dir(tmp_path):
    out = tmp_path / "missing"
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("не существует" in error for error in plan.errors)


def test_plan_outputs_output_dir_is_a_file(tmp_path):
    out = tmp_path / "not_a_dir"
    out.write_text("x", encoding="utf-8")
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("не является папкой" in error for error in plan.errors)


def test_plan_outputs_uses_field_token(tmp_path):
    session = Session(name_mask="{поле:номер акта}_{шаблон}")
    session.add_file(_make_docx(tmp_path))
    session.update_values({"номер акта": "12", "имя": "Аня"})
    plan = session.plan_outputs(NOW)
    assert plan.ok
    assert plan.targets[0].name == "12_a.docx"


def test_plan_outputs_reports_empty_field_token(tmp_path):
    session = Session(name_mask="{поле:номер}")
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("номер" in error for error in plan.errors)


def test_plan_outputs_reports_unknown_token(tmp_path):
    session = Session(name_mask="{неизвестно}")
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("неизвестный" in error for error in plan.errors)


def test_plan_outputs_reports_duplicate_names(tmp_path):
    first_dir = tmp_path / "one"
    second_dir = tmp_path / "two"
    first_dir.mkdir()
    second_dir.mkdir()
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(first_dir, "act.docx"))
    session.add_file(_make_docx(second_dir, "act.docx"))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("Одинаковые" in error for error in plan.errors)


def test_plan_outputs_refuses_to_overwrite_a_source_template(tmp_path):
    session = Session(output_dir=tmp_path, name_mask="{шаблон}")
    source = _make_docx(tmp_path)
    session.add_file(source)
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("исходным" in error for error in plan.errors)


def test_save_writes_output_and_reports(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    report = session.save(plan, overwrite=True, skip_existing=False)
    assert report.saved_count == 1
    assert report.failed_count == 0
    assert report.skipped_count == 0
    target = plan.targets[0]
    with zipfile.ZipFile(io.BytesIO(target.read_bytes())) as archive:
        assert "Аня" in archive.read("word/document.xml").decode("utf-8")
    text = format_report(report)
    assert "[СОХРАНЕНО]" in text
    assert str(target) in text


def test_save_skips_existing_targets(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    plan.targets[0].write_bytes(b"old")
    report = session.save(plan, overwrite=False, skip_existing=True)
    assert report.skipped_count == 1
    assert plan.targets[0].read_bytes() == b"old"
    assert "[ПРОПУЩЕН]" in format_report(report)


def test_save_overwrites_existing_targets(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    plan.targets[0].write_bytes(b"old")
    report = session.save(plan, overwrite=True, skip_existing=False)
    assert report.saved_count == 1
    assert plan.targets[0].read_bytes() != b"old"


def test_save_fails_when_target_exists_and_no_choice_was_made(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    plan.targets[0].write_bytes(b"old")
    report = session.save(plan, overwrite=False, skip_existing=False)
    assert report.failed_count == 1
    assert "уже существует" in report.results[0].error


def test_save_continues_after_one_file_fails(tmp_path, monkeypatch):
    out = tmp_path / "out"
    out.mkdir()
    good = _make_docx(tmp_path, "good.docx")
    bad = _make_docx(tmp_path, "bad.docx")
    session = Session(output_dir=out)
    session.add_file(good)
    session.add_file(bad)
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    real_fill = session_module.fill_file

    def fake_fill(path, data, values):
        if path.name == "bad.docx":
            raise OSError("boom")
        return real_fill(path, data, values)

    monkeypatch.setattr(session_module, "fill_file", fake_fill)
    report = session.save(plan, overwrite=True, skip_existing=False)
    assert report.saved_count == 1
    assert report.failed_count == 1
    assert report.results[1].error == "boom"
    assert plan.targets[0].exists()


def test_save_report_summary():
    report = SaveReport(
        results=[
            SaveResult(Path("a"), Path("out/a"), "saved"),
            SaveResult(Path("b"), Path("out/b"), "skipped"),
            SaveResult(Path("c"), Path("out/c"), "failed", "boom"),
        ]
    )
    assert report.summary() == "Сохранено: 1, пропущено: 1, ошибок: 1"
    assert report.has_problems
    assert report.saved_count == 1
    assert report.skipped_count == 1
    assert report.failed_count == 1


def test_extract_and_fill_dispatch(tmp_path):
    docx_path = _make_docx(tmp_path)
    xlsx_path = _make_xlsx(tmp_path)
    assert extract_fields(docx_path, docx_path.read_bytes()) == {"имя"}
    assert extract_fields(xlsx_path, xlsx_path.read_bytes()) == {"сумма"}
    result = fill_file(docx_path, docx_path.read_bytes(), {"имя": "Аня"})
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        assert "Аня" in archive.read("word/document.xml").decode("utf-8")
    with pytest.raises(TemplateError):
        extract_fields(tmp_path / "notes.txt", b"x")


def test_atomic_helpers(tmp_path):
    target = tmp_path / "out.docx"
    assert temp_file_for(target) == tmp_path / ".out.docx.tmp"
    save_atomically(target, b"payload")
    assert target.read_bytes() == b"payload"
    assert list(tmp_path.iterdir()) == [target]
    assert summarize_errors([]) == ""
    assert "Ошибки (1)" in summarize_errors(["boom"])


def test_output_plan_ok_property():
    assert OutputPlan([], []).ok
    assert not OutputPlan([], ["boom"]).ok


def test_default_name_mask_constant():
    assert DEFAULT_NAME_MASK == "{шаблон}_{дата}_{время}"


def test_session_expands_user_in_output_dir():
    session = Session(output_dir="~/tplfill-out")
    assert session.output_dir == Path("~/tplfill-out").expanduser()


def test_plan_outputs_name_error_skips_source_collision(tmp_path):
    session = Session(output_dir=tmp_path, name_mask="{поле:missing}")
    session.add_file(_make_docx(tmp_path))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("missing" in error for error in plan.errors)
    assert not any("исходным" in error for error in plan.errors)


def test_plan_outputs_name_error_skips_duplicate_check(tmp_path):
    first_dir = tmp_path / "one"
    second_dir = tmp_path / "two"
    first_dir.mkdir()
    second_dir.mkdir()
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out, name_mask="{поле:missing}")
    session.add_file(_make_docx(first_dir, "act.docx"))
    session.add_file(_make_docx(second_dir, "act.docx"))
    plan = session.plan_outputs(NOW)
    assert not plan.ok
    assert any("missing" in error for error in plan.errors)
    assert not any("Одинаковые" in error for error in plan.errors)


def test_format_report_shows_failed_target():
    target = Path("out/c.docx")
    report = SaveReport(
        results=[SaveResult(Path("c.docx"), target, "failed", "boom")]
    )
    text = format_report(report)
    assert "[ОШИБКА]" in text
    assert str(target) in text
    assert "boom" in text


def test_save_atomically_refuses_overwrite_when_false(tmp_path):
    target = tmp_path / "out.docx"
    target.write_bytes(b"old")
    with pytest.raises(FileExistsError):
        save_atomically(target, b"new", overwrite=False)
    assert target.read_bytes() == b"old"
    assert list(tmp_path.iterdir()) == [target]


def test_save_atomically_creates_without_overwrite(tmp_path):
    target = tmp_path / "out.docx"
    save_atomically(target, b"new", overwrite=False)
    assert target.read_bytes() == b"new"
    assert list(tmp_path.iterdir()) == [target]


def test_save_atomically_falls_back_when_hard_links_fail(tmp_path, monkeypatch):
    if session_module.os.name != "nt":
        pytest.skip("os.rename fallback is Windows-only")

    def no_links(*args, **kwargs):
        raise OSError("hard links are not available")

    monkeypatch.setattr(session_module.os, "link", no_links)
    target = tmp_path / "out.docx"
    save_atomically(target, b"new", overwrite=False)
    assert target.read_bytes() == b"new"
    assert list(tmp_path.iterdir()) == [target]


def test_save_atomically_fallback_refuses_existing_target(tmp_path, monkeypatch):
    if session_module.os.name != "nt":
        pytest.skip("os.rename fallback is Windows-only")

    def no_links(*args, **kwargs):
        raise OSError("hard links are not available")

    monkeypatch.setattr(session_module.os, "link", no_links)
    target = tmp_path / "out.docx"
    target.write_bytes(b"old")
    with pytest.raises(FileExistsError):
        save_atomically(target, b"new", overwrite=False)
    assert target.read_bytes() == b"old"
    assert list(tmp_path.iterdir()) == [target]


def test_save_does_not_overwrite_target_created_during_fill(tmp_path, monkeypatch):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    target = plan.targets[0]
    real_fill = session_module.fill_file

    def racing_fill(path, data, values):
        target.write_bytes(b"appeared later")
        return real_fill(path, data, values)

    monkeypatch.setattr(session_module, "fill_file", racing_fill)
    report = session.save(
        plan, overwrite=False, skip_existing=False, existing_targets=[]
    )
    assert report.failed_count == 1
    assert target.read_bytes() == b"appeared later"
    assert "уже существует" in report.results[0].error


def test_save_skips_target_created_during_fill_when_skip_existing(tmp_path, monkeypatch):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    target = plan.targets[0]
    real_fill = session_module.fill_file

    def racing_fill(path, data, values):
        target.write_bytes(b"appeared later")
        return real_fill(path, data, values)

    monkeypatch.setattr(session_module, "fill_file", racing_fill)
    report = session.save(
        plan, overwrite=False, skip_existing=True, existing_targets=[]
    )
    assert report.skipped_count == 1
    assert target.read_bytes() == b"appeared later"


def test_save_overwrites_only_confirmed_targets(tmp_path, monkeypatch):
    out = tmp_path / "out"
    out.mkdir()
    first = _make_docx(tmp_path, "first.docx")
    second = _make_docx(tmp_path, "second.docx")
    session = Session(output_dir=out)
    session.add_file(first)
    session.add_file(second)
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    confirmed = plan.targets[0]
    late = plan.targets[1]
    confirmed.write_bytes(b"old")
    real_fill = session_module.fill_file

    def racing_fill(path, data, values):
        if path == second:
            late.write_bytes(b"appeared later")
        return real_fill(path, data, values)

    monkeypatch.setattr(session_module, "fill_file", racing_fill)
    report = session.save(
        plan,
        overwrite=True,
        skip_existing=False,
        existing_targets=[confirmed],
    )
    assert report.saved_count == 1
    assert report.failed_count == 1
    assert confirmed.read_bytes() != b"old"
    assert late.read_bytes() == b"appeared later"


def test_save_does_not_overwrite_unconfirmed_target_even_with_overwrite(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    session = Session(output_dir=out)
    session.add_file(_make_docx(tmp_path))
    session.update_values({"имя": "Аня"})
    plan = session.plan_outputs(NOW)
    target = plan.targets[0]
    target.write_bytes(b"old")
    report = session.save(
        plan, overwrite=True, skip_existing=False, existing_targets=[]
    )
    assert report.failed_count == 1
    assert target.read_bytes() == b"old"
    assert "уже существует" in report.results[0].error
