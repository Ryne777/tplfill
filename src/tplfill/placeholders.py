"""Shared placeholder syntax for .docx and .xlsx templates."""

from __future__ import annotations

import re

PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def placeholder_names(text: str) -> set[str]:
    """Return all placeholder names found in ``text``."""
    return {match.group(1) for match in PLACEHOLDER_RE.finditer(text)}
