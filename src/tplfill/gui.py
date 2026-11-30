"""Tkinter front-end: load .docx/.xlsx templates, fill shared fields,
save dated copies next to the source files.

Run with ``python -m tplfill``.
"""

from __future__ import annotations

import os
import tkinter as tk
import tkinter.filedialog
import tkinter.messagebox
from datetime import datetime
from pathlib import Path

from . import docx, xlsx


class TemplateError(ValueError):
    """Raised when a file does not look like a supported template."""


def extract_fields(path: Path, data: bytes) -> set[str]:
    """Return the placeholder names of one template, dispatched by suffix.

    Raises:
        TemplateError: If the suffix is not .docx/.xlsx.
        docx.DocxError / xlsx.XlsxError: If the data cannot be read.
    """
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return docx.extract_placeholders(data)
    if suffix == ".xlsx":
        return xlsx.extract_placeholders(data)
    raise TemplateError(f"unsupported file type: {path.name} (expected .docx or .xlsx)")


def fill_file(path: Path, data: bytes, values: dict[str, str]) -> bytes:
    """Return filled bytes for one template, dispatched by file suffix.

    Raises:
        TemplateError: If the suffix is not .docx/.xlsx.
        docx.DocxError / xlsx.XlsxError: If the data cannot be read.
    """
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return docx.fill(data, values)
    if suffix == ".xlsx":
        return xlsx.fill(data, values)
    raise TemplateError(f"unsupported file type: {path.name} (expected .docx or .xlsx)")


def output_name_for(path: Path, now: datetime) -> Path:
    """Copy name beside the template: ``<template>_<YYYY-MM-DD_HH-MM>.<ext>``."""
    return path.with_name(f"{path.stem}_{now:%Y-%m-%d_%H-%M}{path.suffix}")


def temp_file_for(target: Path) -> Path:
    """Deterministic side-car temporary name used for atomic saves."""
    return target.with_name(f".{target.name}.tmp")


def save_atomically(target: Path, data: bytes) -> None:
    """Write ``data`` to ``target`` without ever leaving a half-written file.

    The payload is first written to a side-car temporary file in the same
    folder, then moved over the target with an atomic ``os.replace``. The
    target is overwritten if it already exists.
    """
    temp = temp_file_for(target)
    try:
        temp.write_bytes(data)
        os.replace(temp, target)
    except BaseException:
        if temp.exists():
            temp.unlink()
        raise


def summarize_errors(errors: list[str]) -> str:
    """Human-readable summary for the status bar / dialog."""
    if not errors:
        return ""
    return f"Ошибки ({len(errors)}):" + "".join(
        f"\n{i}. {msg}" for i, msg in enumerate(errors, 1)
    )


class App:
    """Main window: template list, merged field form, save button."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Заполнение шаблонов")
        self.root.geometry("680x480")
        self.files: list[tuple[Path, bytes]] = []
        self.field_entries: dict[str, tk.Entry] = {}
        self._build_widgets()

    def _build_widgets(self) -> None:
        toolbar = tk.Frame(self.root)
        toolbar.pack(fill="x", padx=8, pady=8)
        tk.Button(toolbar, text="Добавить файлы…", command=self.add_files).pack(
            side="left"
        )
        tk.Button(
            toolbar, text="Заполнить и сохранить", command=self.fill_and_save
        ).pack(side="left", padx=8)

        # Bottom slab, packed outermost-first: status bar, then the pinned
        # templates list, then its label.
        self.status = tk.Label(self.root, text="", anchor="w")
        self.status.pack(side="bottom", fill="x", padx=8, pady=(0, 4))

        self.file_list = tk.Listbox(self.root, height=5)
        self.file_list.pack(side="bottom", fill="x", padx=8)
        tk.Label(self.root, text="Шаблоны:").pack(side="bottom", anchor="w", padx=8)

        # Middle slab: the merged field form expands to all remaining space,
        # and its scrollbar hugs the field list exactly (same height and edge).
        tk.Label(self.root, text="Поля (общий список):").pack(
            side="top", anchor="w", padx=8, pady=(8, 0)
        )
        container = tk.Frame(self.root)
        container.pack(side="top", fill="both", expand=True, padx=8)
        self.fields_canvas = tk.Canvas(container, highlightthickness=0)
        self.fields_scrollbar = tk.Scrollbar(
            container, orient="vertical", command=self.fields_canvas.yview
        )
        self.fields_frame = tk.Frame(self.fields_canvas)
        self._fields_window = self.fields_canvas.create_window(
            (0, 0), window=self.fields_frame, anchor="nw"
        )
        self.fields_frame.bind(
            "<Configure>",
            lambda event: self.fields_canvas.configure(
                scrollregion=self.fields_canvas.bbox("all")
            ),
        )
        self.fields_canvas.bind(
            "<Configure>",
            lambda event: self.fields_canvas.itemconfigure(
                self._fields_window, width=event.width
            ),
        )
        self.fields_canvas.configure(yscrollcommand=self.fields_scrollbar.set)
        self.fields_scrollbar.pack(side="right", fill="y")
        self.fields_canvas.pack(side="left", fill="both", expand=True)

    def add_files(self) -> None:
        chosen = tk.filedialog.askopenfilenames(
            title="Выберите шаблоны (.docx / .xlsx)",
            filetypes=[("Шаблоны", "*.docx *.xlsx"), ("Все файлы", "*.*")],
        )
        for name in chosen:
            self._add_file(Path(name))
        if chosen:
            self.refresh_fields()
            self.set_status(f"Загружено шаблонов: {len(self.files)}")

    def _add_file(self, path: Path) -> None:
        if any(existing.resolve() == path.resolve() for existing, _ in self.files):
            return
        try:
            data = path.read_bytes()
            extract_fields(path, data)  # fail fast on unreadable files
        except (TemplateError, docx.DocxError, xlsx.XlsxError, OSError) as exc:
            self.set_status(f"Не удалось загрузить {path.name}: {exc}")
            return
        self.files.append((path, data))
        self.file_list.insert("end", str(path))

    def refresh_fields(self) -> None:
        """Rebuild the merged field form, keeping values already typed."""
        previous = {name: entry.get() for name, entry in self.field_entries.items()}
        fields: set[str] = set()
        for path, data in self.files:
            fields |= extract_fields(path, data)
        for child in self.fields_frame.winfo_children():
            child.destroy()
        self.field_entries.clear()
        for row, field in enumerate(sorted(fields)):
            label = tk.Label(self.fields_frame, text=field)
            label.grid(row=row, column=0, sticky="w", padx=4, pady=2)
            entry = tk.Entry(self.fields_frame)
            entry.grid(row=row, column=1, sticky="ew", padx=4, pady=2)
            entry.insert(0, previous.get(field, ""))
            self.field_entries[field] = entry
        self.fields_frame.columnconfigure(1, weight=1)

    def fill_and_save(self) -> None:
        if not self.files:
            self.set_status("Сначала добавьте файлы")
            return
        values = {name: entry.get() for name, entry in self.field_entries.items()}
        errors: list[str] = []
        for path, data in self.files:
            try:
                filled = fill_file(path, data, values)
                save_atomically(output_name_for(path, datetime.now()), filled)
            except (TemplateError, docx.DocxError, xlsx.XlsxError, OSError) as exc:
                errors.append(f"{path.name}: {exc}")
        if errors:
            self.set_status(summarize_errors(errors))
            tk.messagebox.showerror("Ошибки сохранения", "\n".join(errors))
        else:
            self.set_status(f"Сохранено: {len(self.files)}")

    def set_status(self, text: str) -> None:
        self.status.config(text=text)


def main() -> None:
    root = tk.Tk()
    App(root)
    root.mainloop()
