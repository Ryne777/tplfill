"""Tkinter front-end: load templates, fill shared fields, preview and save.

Run with ``python -m tplfill``.
"""

from __future__ import annotations

import os
import tkinter as tk
import tkinter.filedialog
import tkinter.messagebox
import tkinter.ttk as ttk
from datetime import datetime
from pathlib import Path
from typing import Iterable

from . import docx, xlsx
from .naming import DEFAULT_NAME_MASK, build_output_name
from .preview import build_previews
from .session import (
    SaveReport,
    Session,
    TemplateError,
    extract_fields,
    fill_file,
    format_report,
    save_atomically,
    summarize_errors,
    temp_file_for,
)
from .settings import Settings, load_settings, save_settings

try:  # The only optional runtime dependency: files/folders drag&drop.
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # pragma: no cover - exercised on machines without tkdnd
    DND_FILES = None
    TkinterDnD = None

_TEMPLATE_SUFFIXES = {".docx", ".xlsx"}


def output_name_for(path: Path, now: datetime) -> Path:
    """Legacy helper: dated copy beside the template using the default mask."""
    return path.with_name(build_output_name(DEFAULT_NAME_MASK, path, {}, now))


def expand_paths(paths: Iterable[Path]) -> list[Path]:
    """Expand dropped folders to their immediate .docx/.xlsx files."""
    expanded: list[Path] = []
    for raw in paths:
        path = Path(raw)
        if path.is_dir():
            try:
                children = sorted(path.iterdir(), key=lambda item: item.name.casefold())
            except OSError:
                expanded.append(path)
                continue
            expanded.extend(
                child
                for child in children
                if child.is_file() and child.suffix.lower() in _TEMPLATE_SUFFIXES
            )
        else:
            expanded.append(path)
    return expanded


class PreviewWindow(tk.Toplevel):
    """Read-only, tabbed preview of the future documents."""

    def __init__(self, master: tk.Misc, previews) -> None:
        super().__init__(master)
        self.title("Предпросмотр")
        self.geometry("760x560")
        self.minsize(600, 400)
        self.transient(master)

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=8, pady=(8, 4))
        for preview in previews:
            self._add_tab(notebook, preview)

        tk.Button(self, text="Закрыть", command=self.destroy).pack(pady=(0, 8))
        self.grab_set()

    def _add_tab(self, notebook: ttk.Notebook, preview) -> None:
        frame = tk.Frame(notebook)
        notebook.add(frame, text=preview.source.name)

        lines = [f"Шаблон: {preview.source}"]
        if preview.target is not None:
            lines.append(
                f"Имя результата на момент предпросмотра: {preview.target}"
            )
        else:
            lines.append("Имя результата: не задано")
        if preview.error:
            lines.append(f"Ошибка: {preview.error}")

        tk.Label(
            frame,
            text="\n".join(lines),
            anchor="w",
            justify="left",
            wraplength=700,
            fg="red" if preview.error else "black",
        ).pack(fill="x", padx=4, pady=4)

        body = tk.Frame(frame)
        body.pack(fill="both", expand=True)
        text = tk.Text(body, wrap="word", height=10)
        scrollbar = tk.Scrollbar(body, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)

        if preview.blocks:
            for block in preview.blocks:
                text.insert("end", f"[{block.location}]\n{block.text}\n\n")
        else:
            text.insert("end", "Нет текста для предпросмотра.")
        text.configure(state="disabled")


class ReportWindow(tk.Toplevel):
    """Save report with source -> target lines and an output-folder button."""

    def __init__(
        self,
        master: tk.Misc,
        report: SaveReport,
        settings: Settings,
        on_toggle,
    ) -> None:
        super().__init__(master)
        self.report = report
        self._on_toggle = on_toggle
        self.title("Отчёт о сохранении")
        self.geometry("760x480")
        self.minsize(560, 320)
        self.transient(master)

        body = tk.Frame(self)
        body.pack(fill="both", expand=True, padx=8, pady=8)
        text = tk.Text(body, wrap="word", height=12)
        scrollbar = tk.Scrollbar(body, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)
        text.insert("1.0", format_report(report))
        text.configure(state="disabled")

        controls = tk.Frame(self)
        controls.pack(fill="x", padx=8, pady=(0, 8))
        if report.output_dir is not None:
            tk.Button(
                controls, text="Открыть папку", command=self._open_folder
            ).pack(side="left")

        self.hide_var = tk.BooleanVar(value=settings.hide_success_report)
        ttk.Checkbutton(
            controls,
            text="Не показывать при успехе",
            variable=self.hide_var,
            command=self._toggle,
        ).pack(side="left", padx=8)
        tk.Button(controls, text="Закрыть", command=self.destroy).pack(side="right")

        self.grab_set()

    def _toggle(self) -> None:
        self._on_toggle(self.hide_var.get())

    def _open_folder(self) -> None:
        folder = self.report.output_dir
        if folder is None:
            return
        try:
            os.startfile(str(folder))  # type: ignore[attr-defined]
        except (AttributeError, OSError) as exc:
            tk.messagebox.showerror(
                "Не удалось открыть папку", str(exc), parent=self
            )


class App:
    """Main window: toolbar, shared field form, save row, template list."""

    def __init__(
        self,
        root: tk.Tk,
        dnd_available: bool = False,
        settings: Settings | None = None,
        settings_path: Path | None = None,
    ) -> None:
        self.root = root
        self.settings_path = settings_path
        self.settings = (
            settings
            if settings is not None
            else load_settings(settings_path)
            if settings_path is not None
            else load_settings()
        )
        self.dnd_available = bool(
            dnd_available
            and hasattr(root, "drop_target_register")
            and hasattr(root, "dnd_bind")
        )
        self.session = Session(
            output_dir=self.settings.output_dir or None,
            name_mask=self.settings.name_mask or DEFAULT_NAME_MASK,
        )
        self.field_entries: dict[str, tk.Entry] = {}

        root.title("Заполнение шаблонов")
        root.geometry("760x560")
        root.minsize(640, 480)
        self._build_widgets()
        self._setup_dnd()
        root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_widgets(self) -> None:
        self.toolbar = tk.Frame(self.root)
        self.toolbar.pack(fill="x", padx=8, pady=8)
        self.add_button = tk.Button(
            self.toolbar, text="Добавить файлы…", command=self.add_files
        )
        self.add_button.pack(side="left")
        self.add_folder_button: tk.Button | None = None
        if not self.dnd_available:
            self._add_folder_fallback()

        self.remove_button = tk.Button(
            self.toolbar, text="Удалить", command=self.remove_selected
        )
        self.remove_button.pack(side="left", padx=(8, 0))
        self.preview_button = tk.Button(
            self.toolbar, text="Предпросмотр", command=self.show_preview
        )
        self.preview_button.pack(side="left", padx=(8, 0))
        self.save_button = tk.Button(
            self.toolbar, text="Заполнить и сохранить", command=self.fill_and_save
        )
        self.save_button.pack(side="left", padx=(8, 0))

        # Bottom slab, packed outermost-first: status bar, pinned templates
        # list, its label, then the compact save row above it.
        self.status = tk.Label(self.root, text="", anchor="w")
        self.status.pack(side="bottom", fill="x", padx=8, pady=(0, 4))

        self.file_list = tk.Listbox(
            self.root, height=5, selectmode="extended", exportselection=False
        )
        self.file_list.pack(side="bottom", fill="x", padx=8)
        self.file_list.bind("<<ListboxSelect>>", lambda _: self._update_buttons())
        self.file_list.bind("<Delete>", lambda _: self.remove_selected())
        tk.Label(self.root, text="Шаблоны:").pack(
            side="bottom", anchor="w", padx=8
        )

        self._build_save_row()

        # Middle slab: the merged field form expands to all remaining space,
        # and its scrollbar hugs the field list exactly (same height and edge).
        header = tk.Frame(self.root)
        header.pack(side="top", fill="x", padx=8, pady=(8, 0))
        tk.Label(header, text="Поля (общий список):").pack(side="left")
        self.empty_counter = tk.Label(header, text="Заполнено 0 из 0", fg="gray")
        self.empty_counter.pack(side="right")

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

        self._update_buttons()

    def _build_save_row(self) -> None:
        self.save_frame = tk.Frame(self.root)
        self.save_frame.pack(side="bottom", fill="x", padx=8, pady=(6, 0))

        self.output_var = tk.StringVar(value=self.settings.output_dir)
        self.mask_var = tk.StringVar(
            value=self.settings.name_mask or DEFAULT_NAME_MASK
        )

        tk.Label(self.save_frame, text="Папка результатов:").grid(
            row=0, column=0, sticky="w"
        )
        self.output_entry = tk.Entry(self.save_frame, textvariable=self.output_var)
        self.output_entry.grid(row=0, column=1, sticky="ew", padx=4)
        self.output_button = tk.Button(
            self.save_frame, text="Выбрать…", command=self.choose_output_dir
        )
        self.output_button.grid(row=0, column=2, sticky="ew")
        tk.Label(
            self.save_frame, text="пусто = папка шаблона", fg="gray"
        ).grid(row=0, column=3, sticky="w", padx=(4, 0))

        tk.Label(self.save_frame, text="Маска имени:").grid(
            row=1, column=0, sticky="w", pady=(4, 0)
        )
        self.mask_entry = tk.Entry(self.save_frame, textvariable=self.mask_var)
        self.mask_entry.grid(row=1, column=1, sticky="ew", padx=4, pady=(4, 0))
        tk.Label(
            self.save_frame,
            text="Токены: {шаблон}, {дата}, {время}, {поле:имя}",
            fg="gray",
        ).grid(row=2, column=1, columnspan=3, sticky="w", padx=4)
        self.save_frame.columnconfigure(1, weight=1)

        for widget in (self.output_entry, self.mask_entry):
            widget.bind("<FocusOut>", lambda _: self._apply_settings_from_ui())
            widget.bind("<Return>", lambda _: self._apply_settings_from_ui())

    def _add_folder_fallback(self) -> None:
        if self.add_folder_button is not None:
            return
        self.add_folder_button = tk.Button(
            self.toolbar, text="Добавить папку…", command=self.add_folder
        )
        if hasattr(self, "remove_button"):
            # DnD broke at runtime: keep the folder button next to "Добавить".
            self.add_folder_button.pack(
                side="left", padx=(8, 0), before=self.remove_button
            )
        else:
            self.add_folder_button.pack(side="left", padx=(8, 0))

    def _setup_dnd(self) -> None:
        if not self.dnd_available or TkinterDnD is None or DND_FILES is None:
            return
        try:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", self._on_drop)
            self.root.dnd_bind(
                "<<DropEnter>>",
                lambda _: self.set_status("Отпустите файлы или папки…"),
            )
            self.root.dnd_bind("<<DropLeave>>", lambda _: self.set_status(""))
        except Exception as exc:  # pragma: no cover - tkdnd may be missing
            self.dnd_available = False
            self._add_folder_fallback()
            self.set_status(f"Drag&drop недоступен: {exc}")

    def _on_drop(self, event) -> None:
        try:
            raw_paths = self.root.tk.splitlist(event.data)
        except Exception as exc:
            self.set_status(f"Не удалось прочитать перенос: {exc}")
            return
        if raw_paths:
            self.add_paths(Path(item) for item in raw_paths)

    def add_files(self) -> None:
        chosen = tk.filedialog.askopenfilenames(
            title="Выберите шаблоны (.docx / .xlsx)",
            filetypes=[("Шаблоны", "*.docx *.xlsx"), ("Все файлы", "*.*")],
        )
        if chosen:
            self.add_paths(Path(name) for name in chosen)

    def add_folder(self) -> None:
        chosen = tk.filedialog.askdirectory(title="Выберите папку с шаблонами")
        if chosen:
            self.add_paths([Path(chosen)])

    def add_paths(self, paths: Iterable[Path]) -> None:
        expanded = expand_paths(paths)
        added = 0
        duplicates = 0
        errors: list[str] = []
        for path in expanded:
            try:
                if self.session.add_file(path):
                    added += 1
                else:
                    duplicates += 1
            except (TemplateError, docx.DocxError, xlsx.XlsxError, OSError) as exc:
                errors.append(f"{path.name}: {exc}")

        self._refresh_file_list()
        self.refresh_fields()
        self._update_buttons()

        parts: list[str] = []
        if added:
            parts.append(f"Добавлено: {added}")
        if duplicates:
            parts.append(f"Уже было: {duplicates}")
        if errors:
            parts.append(f"Не удалось: {len(errors)}; {errors[0]}")
        if not expanded:
            parts.append("Не найдено шаблонов .docx/.xlsx")
        self.set_status("; ".join(parts))

    def _refresh_file_list(self) -> None:
        self.file_list.delete(0, "end")
        for item in self.session.files:
            self.file_list.insert("end", str(item.path))

    def refresh_fields(self) -> None:
        """Rebuild the merged field form, keeping values already typed."""
        previous = {name: entry.get() for name, entry in self.field_entries.items()}
        for child in self.fields_frame.winfo_children():
            child.destroy()
        self.field_entries.clear()

        for row, field in enumerate(self.session.merged_fields()):
            label = tk.Label(self.fields_frame, text=field)
            label.grid(row=row, column=0, sticky="w", padx=4, pady=2)
            entry = tk.Entry(self.fields_frame)
            entry.grid(row=row, column=1, sticky="ew", padx=4, pady=2)
            entry.insert(0, previous.get(field, ""))
            entry.bind("<KeyRelease>", lambda _: self._update_empty_state())
            entry.bind("<FocusOut>", lambda _: self._update_empty_state())
            self.field_entries[field] = entry

        self.fields_frame.columnconfigure(1, weight=1)
        self._update_empty_state()

    def _sync_values(self) -> None:
        self.session.update_values(
            {name: entry.get() for name, entry in self.field_entries.items()}
        )

    def _update_empty_state(self) -> None:
        self._sync_values()
        filled = 0
        for entry in self.field_entries.values():
            if entry.get().strip():
                filled += 1
                entry.configure(bg="white")
            else:
                entry.configure(bg="#ffe0e0")
        total = len(self.field_entries)
        self.empty_counter.config(text=f"Заполнено {filled} из {total}")

    def _update_buttons(self) -> None:
        has_files = bool(self.session.files)
        self.preview_button.config(state="normal" if has_files else "disabled")
        self.remove_button.config(
            state="normal" if self.file_list.curselection() else "disabled"
        )

    def remove_selected(self) -> None:
        selection = self.file_list.curselection()
        if not selection:
            return
        paths = [Path(self.file_list.get(index)) for index in selection]
        removed = self.session.remove(paths)
        self._refresh_file_list()
        self.refresh_fields()
        self._update_buttons()
        self.set_status(
            f"Удалено: {removed}; осталось: {len(self.session.files)}"
        )

    def choose_output_dir(self) -> None:
        initial = self.output_var.get().strip()
        if not initial and self.session.files:
            initial = str(self.session.files[0].path.parent)
        chosen = tk.filedialog.askdirectory(
            title="Папка результатов", initialdir=initial or str(Path.home())
        )
        if chosen:
            self.output_var.set(chosen)
            self._apply_settings_from_ui()
            self.set_status(f"Папка результатов: {chosen}")

    def _apply_settings_from_ui(self) -> None:
        raw_output = self.output_var.get().strip()
        raw_mask = self.mask_var.get().strip()
        mask = raw_mask or DEFAULT_NAME_MASK
        if raw_mask != mask:
            self.mask_var.set(mask)

        self.session.output_dir = Path(raw_output).expanduser() if raw_output else None
        self.session.name_mask = mask
        self.settings.output_dir = raw_output
        self.settings.name_mask = mask
        self._save_settings()

    def _save_settings(self) -> None:
        try:
            save_settings(self.settings, self.settings_path)
        except OSError as exc:
            self.set_status(f"Не удалось сохранить настройки: {exc}")

    def _on_hide_success_changed(self, value: bool) -> None:
        self.settings.hide_success_report = value
        self._save_settings()

    def _on_close(self) -> None:
        self._apply_settings_from_ui()
        self.root.destroy()

    def show_preview(self) -> None:
        if not self.session.files:
            self.set_status("Сначала добавьте файлы")
            return
        self._apply_settings_from_ui()
        self._sync_values()
        previews = build_previews(self.session, datetime.now())
        PreviewWindow(self.root, previews)
        self.set_status(f"Предпросмотр: {len(previews)}")

    def fill_and_save(self) -> None:
        if not self.session.files:
            self.set_status("Сначала добавьте файлы")
            return
        self._apply_settings_from_ui()
        self._sync_values()

        now = datetime.now()
        plan = self.session.plan_outputs(now)
        if not plan.ok:
            self.set_status(summarize_errors(plan.errors))
            tk.messagebox.showerror(
                "Проверьте имена результатов",
                "\n".join(plan.errors),
                parent=self.root,
            )
            return

        existing = [target for target in plan.targets if target.exists()]
        # A target that appears after this check must not be overwritten
        # silently: only an explicit "Yes" below enables overwriting.
        overwrite = False
        skip_existing = False
        if existing:
            shown = "\n".join(str(target) for target in existing[:10])
            if len(existing) > 10:
                shown += f"\n… и ещё {len(existing) - 10}"
            answer = tk.messagebox.askyesnocancel(
                "Файлы уже существуют",
                f"{shown}\n\n"
                "Да — перезаписать все\n"
                "Нет — пропустить существующие\n"
                "Отмена — ничего не сохранять",
                parent=self.root,
            )
            if answer is None:
                self.set_status("Сохранение отменено")
                return
            if answer:
                overwrite = True
            else:
                skip_existing = True

        empty = self.session.empty_fields()
        if empty and not tk.messagebox.askyesno(
            "Пустые поля",
            "Не заполнены поля:\n" + "\n".join(empty) + "\n\nСохранить всё равно?",
            parent=self.root,
        ):
            self.set_status("Сохранение отменено")
            return

        report = self.session.save(
            plan,
            overwrite=overwrite,
            skip_existing=skip_existing,
            existing_targets=existing,
        )
        self.set_status(report.summary())
        if report.has_problems or not self.settings.hide_success_report:
            ReportWindow(
                self.root,
                report,
                self.settings,
                self._on_hide_success_changed,
            )

    def set_status(self, text: str) -> None:
        self.status.config(text=text)


def _create_root() -> tuple[tk.Tk, bool]:
    if TkinterDnD is not None:
        try:
            return TkinterDnD.Tk(), True
        except Exception:  # pragma: no cover - tkdnd runtime failure
            pass
    return tk.Tk(), False


def main() -> None:
    root, dnd_available = _create_root()
    App(root, dnd_available=dnd_available)
    root.mainloop()
