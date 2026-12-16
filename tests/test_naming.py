"""Tests for tplfill.naming: output file name masks."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pytest

from tplfill.naming import (
    DEFAULT_NAME_MASK,
    NameMaskError,
    build_output_name,
    sanitize_filename,
    validate_name_mask,
)

NOW = datetime(2026, 11, 27, 14, 30)


def test_default_mask_matches_legacy_output_name():
    template = Path(r"C:\templates\Отчёт.docx")
    assert (
        build_output_name(DEFAULT_NAME_MASK, template, {}, NOW)
        == "Отчёт_2026-11-27_14-30.docx"
    )


def test_default_mask_keeps_xlsx_extension():
    template = Path(r"C:\templates\Счёт.xlsx")
    assert (
        build_output_name(DEFAULT_NAME_MASK, template, {}, NOW)
        == "Счёт_2026-11-27_14-30.xlsx"
    )


def test_field_token_is_expanded():
    template = Path(r"C:\templates\Акт.docx")
    mask = "{поле:номер акта}_{шаблон}"
    assert (
        build_output_name(mask, template, {"номер акта": "12"}, NOW) == "12_Акт.docx"
    )


def test_field_token_accepts_spaces_around_name():
    template = Path(r"C:\templates\Акт.docx")
    mask = "{ поле:номер акта }"
    assert build_output_name(mask, template, {"номер акта": "12"}, NOW) == "12.docx"


def test_field_token_with_empty_value_raises():
    with pytest.raises(NameMaskError, match="номер"):
        build_output_name("{поле:номер}", Path("a.docx"), {"номер": "  "}, NOW)


def test_field_token_missing_from_values_raises():
    with pytest.raises(NameMaskError, match="номер"):
        build_output_name("{поле:номер}", Path("a.docx"), {}, NOW)


def test_unknown_token_raises():
    with pytest.raises(NameMaskError, match="неизвестный"):
        build_output_name("{неизвестно}", Path("a.docx"), {}, NOW)


def test_unbalanced_braces_raise():
    with pytest.raises(NameMaskError):
        build_output_name("{шаблон", Path("a.docx"), {}, NOW)


def test_empty_mask_raises():
    with pytest.raises(NameMaskError):
        build_output_name("   ", Path("a.docx"), {}, NOW)


def test_invalid_windows_chars_are_sanitized():
    mask = "{поле:имя}"
    result = build_output_name(mask, Path("a.docx"), {"имя": "a/b:c*?"}, NOW)
    assert result == "a_b_c__.docx"


def test_trailing_dots_and_spaces_are_removed():
    mask = "{поле:имя}"
    assert build_output_name(mask, Path("a.docx"), {"имя": "отчёт. "}, NOW) == "отчёт.docx"


def test_reserved_windows_name_is_prefixed():
    mask = "{поле:имя}"
    assert build_output_name(mask, Path("a.docx"), {"имя": "CON"}, NOW) == "_CON.docx"


def test_result_that_sanitizes_to_empty_raises():
    with pytest.raises(NameMaskError):
        build_output_name("{поле:имя}", Path("a.docx"), {"имя": "..."}, NOW)


def test_extension_already_in_mask_is_not_duplicated():
    assert build_output_name("{шаблон}.xlsx", Path("a.xlsx"), {}, NOW) == "a.xlsx"


def test_validate_name_mask_accepts_default():
    assert validate_name_mask(DEFAULT_NAME_MASK) == []


def test_validate_name_mask_reports_all_errors():
    errors = validate_name_mask("{a} {b} {поле:}")
    assert len(errors) == 3


def test_sanitize_filename_replaces_windows_forbidden_chars():
    assert sanitize_filename('a<b>c:d"e/f\\g|h?i*j') == "a_b_c_d_e_f_g_h_i_j"


def test_sanitize_filename_handles_reserved_name_with_extension():
    assert sanitize_filename("con.docx") == "_con.docx"
