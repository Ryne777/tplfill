"""Build output file names from a user-controlled mask."""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Mapping

DEFAULT_NAME_MASK = "{шаблон}_{дата}_{время}"

_TOKEN = re.compile(r"\{([^{}]*)\}")
_FORBIDDEN = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{index}" for index in range(1, 10)),
    *(f"LPT{index}" for index in range(1, 10)),
}


class NameMaskError(ValueError):
    """Raised when a mask cannot produce a valid output file name."""


def validate_name_mask(mask: str) -> list[str]:
    """Return human-readable problems with ``mask``; empty list means valid."""
    if not mask.strip():
        return ["маска имени пуста"]

    errors: list[str] = []
    remainder = _TOKEN.sub("", mask)
    if "{" in remainder or "}" in remainder:
        errors.append("в маске несбалансированные фигурные скобки")

    for raw in _TOKEN.findall(mask):
        token = raw.strip()
        if token in {"шаблон", "дата", "время"}:
            continue
        prefix, separator, name = token.partition(":")
        if prefix == "поле" and separator:
            if not name.strip():
                errors.append("токен {поле:} без имени поля")
            continue
        errors.append(f"неизвестный токен {{{token}}}")
    return errors


def sanitize_filename(name: str) -> str:
    """Make ``name`` safe for Windows: replace forbidden chars, trim endings."""
    cleaned = _FORBIDDEN.sub("_", name).rstrip(" .")
    stem = cleaned.split(".", 1)[0].upper()
    if stem in _RESERVED_NAMES:
        cleaned = "_" + cleaned
    return cleaned


def build_output_name(
    mask: str,
    template: Path,
    values: Mapping[str, str],
    now: datetime,
) -> str:
    """Expand ``mask`` into a complete file name for ``template``.

    Supported tokens: ``{шаблон}``, ``{дата}``, ``{время}`` and
    ``{поле:имя}``. The result always carries the template's extension.
    """
    errors = validate_name_mask(mask)
    if errors:
        raise NameMaskError("; ".join(errors))

    def expand(match: re.Match[str]) -> str:
        token = match.group(1).strip()
        if token == "шаблон":
            return template.stem
        if token == "дата":
            return now.strftime("%Y-%m-%d")
        if token == "время":
            return now.strftime("%H-%M")
        _, _, field = token.partition(":")
        field = field.strip()
        value = str(values.get(field, ""))
        if not value.strip():
            raise NameMaskError(f"поле «{field}» не заполнено")
        return value

    expanded = _TOKEN.sub(expand, mask)
    name = sanitize_filename(expanded)
    if not name.strip(" ."):
        raise NameMaskError("маска имени даёт пустое имя файла")
    suffix = template.suffix
    if suffix and not name.lower().endswith(suffix.lower()):
        name += suffix
    return name
