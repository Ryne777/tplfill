"""Read-only text previews for loaded templates."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Mapping

from . import docx, xlsx
from .naming import NameMaskError, build_output_name
from .placeholders import PLACEHOLDER_RE
from .session import Session


@dataclass(frozen=True)
class PreviewBlock:
    """One visible text block (a Word paragraph or an Excel cell)."""

    location: str
    text: str


@dataclass
class FilePreview:
    """Preview of one template, including its future target path."""

    source: Path
    target: Path | None
    error: str | None
    blocks: list[PreviewBlock]


def substitute_text(text: str, values: Mapping[str, str]) -> str:
    """Replace known placeholders and mark known-but-empty fields."""

    def replace(match) -> str:
        name = match.group(1)
        if name not in values:
            return match.group(0)
        value = str(values[name])
        if not value.strip():
            return f"⟨пусто: {name}⟩"
        return value

    return PLACEHOLDER_RE.sub(replace, text)


def build_previews(session: Session, now: datetime) -> list[FilePreview]:
    """Build previews for every loaded template without writing any file."""
    output_dir = session.resolve_output_dir()
    folder_error: str | None = None
    if not output_dir.exists():
        folder_error = f"Папка результатов не существует: {output_dir}"
    elif not output_dir.is_dir():
        folder_error = f"Папка результатов не является папкой: {output_dir}"

    previews: list[FilePreview] = []
    for item in session.files:
        errors: list[str] = []
        if folder_error is not None:
            errors.append(folder_error)
        target: Path | None = None

        try:
            name = build_output_name(
                session.name_mask, item.path, session.values, now
            )
            target = output_dir / name
        except NameMaskError as exc:
            errors.append(str(exc))

        try:
            suffix = item.path.suffix.lower()
            if suffix == ".docx":
                raw_blocks = [
                    (part, text) for part, text in docx.text_blocks(item.data)
                ]
            elif suffix == ".xlsx":
                raw_blocks = [
                    (f"{sheet}!{cell}", text)
                    for sheet, cell, text in xlsx.text_blocks(item.data)
                ]
            else:
                raw_blocks = []
        except (docx.DocxError, xlsx.XlsxError) as exc:
            errors.append(str(exc))
            raw_blocks = []

        blocks: list[PreviewBlock] = []
        for location, text in raw_blocks:
            substituted = substitute_text(text, session.values)
            if substituted.strip():
                blocks.append(PreviewBlock(location, substituted))

        previews.append(
            FilePreview(
                source=item.path,
                target=target,
                error="; ".join(errors) or None,
                blocks=blocks,
            )
        )
    return previews
