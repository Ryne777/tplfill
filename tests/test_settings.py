"""Tests for tplfill.settings: JSON persistence with safe defaults."""

from __future__ import annotations

import json

from tplfill.naming import DEFAULT_NAME_MASK
from tplfill.settings import (
    Settings,
    default_settings_path,
    load_settings,
    save_settings,
)


def test_defaults_when_file_is_missing(tmp_path):
    assert load_settings(tmp_path / "missing.json") == Settings()


def test_defaults_when_file_is_corrupt(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text("{not json", encoding="utf-8")
    assert load_settings(path) == Settings()


def test_round_trip(tmp_path):
    path = tmp_path / "nested" / "settings.json"
    settings = Settings(
        output_dir=r"D:\результаты",
        name_mask="{поле:номер}_{шаблон}",
        hide_success_report=True,
    )
    save_settings(settings, path)
    assert load_settings(path) == settings


def test_unknown_keys_and_wrong_types_fall_back_to_defaults(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text(
        json.dumps(
            {
                "output_dir": 42,
                "name_mask": "",
                "hide_success_report": "yes",
                "unknown": "ignored",
            }
        ),
        encoding="utf-8",
    )
    assert load_settings(path) == Settings()


def test_empty_name_mask_in_file_uses_default(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text(json.dumps({"name_mask": "   "}), encoding="utf-8")
    assert load_settings(path).name_mask == DEFAULT_NAME_MASK


def test_save_writes_atomically_and_leaves_no_temp(tmp_path):
    path = tmp_path / "settings.json"
    save_settings(Settings(output_dir="x"), path)
    assert path.exists()
    assert [item.name for item in tmp_path.iterdir()] == ["settings.json"]


def test_default_settings_path_uses_appdata(monkeypatch, tmp_path):
    monkeypatch.setenv("APPDATA", str(tmp_path))
    assert default_settings_path() == tmp_path / "tplfill" / "settings.json"


def test_default_settings_path_falls_back_to_home(monkeypatch, tmp_path):
    monkeypatch.delenv("APPDATA", raising=False)
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("USERPROFILE", str(tmp_path))
    assert default_settings_path() == tmp_path / ".tplfill" / "settings.json"
