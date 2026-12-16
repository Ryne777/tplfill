"""Persist small GUI preferences in ``%APPDATA%\\tplfill\\settings.json``."""

from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass
from pathlib import Path

from .naming import DEFAULT_NAME_MASK


@dataclass
class Settings:
    """User preferences; never contains field values."""

    output_dir: str = ""
    name_mask: str = DEFAULT_NAME_MASK
    hide_success_report: bool = False


def default_settings_path() -> Path:
    """Return the per-user settings path, honouring ``%APPDATA%``."""
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "tplfill" / "settings.json"
    return Path.home() / ".tplfill" / "settings.json"


def load_settings(path: Path | None = None) -> Settings:
    """Read settings, falling back to defaults for a missing/corrupt file."""
    path = Path(path) if path is not None else default_settings_path()
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return Settings()
    if not isinstance(raw, dict):
        return Settings()

    settings = Settings()
    output_dir = raw.get("output_dir")
    if isinstance(output_dir, str):
        settings.output_dir = output_dir
    name_mask = raw.get("name_mask")
    if isinstance(name_mask, str) and name_mask.strip():
        settings.name_mask = name_mask
    hide_success = raw.get("hide_success_report")
    if isinstance(hide_success, bool):
        settings.hide_success_report = hide_success
    return settings


def save_settings(settings: Settings, path: Path | None = None) -> None:
    """Write settings atomically, creating the parent folder if needed."""
    path = Path(path) if path is not None else default_settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(f".{path.name}.tmp")
    payload = json.dumps(asdict(settings), ensure_ascii=False, indent=2) + "\n"
    try:
        temp.write_text(payload, encoding="utf-8")
        os.replace(temp, path)
    except BaseException:
        if temp.exists():
            temp.unlink()
        raise
