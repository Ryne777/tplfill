"""Application model: loaded templates, shared values, output planning, saving."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Iterable, Literal, Mapping

from . import docx, xlsx
from .naming import DEFAULT_NAME_MASK, NameMaskError, build_output_name


class TemplateError(ValueError):
    """Raised when a file does not look like a supported template."""


def extract_fields(path: Path, data: bytes) -> set[str]:
    """Return the placeholder names of one template, dispatched by suffix.

    Raises:
        TemplateError: If the suffix is not .docx/.xlsx.
        docx.DocxError / xlsx.XlsxError: If the data cannot be read.
    """
    suffix = Path(path).suffix.lower()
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
    suffix = Path(path).suffix.lower()
    if suffix == ".docx":
        return docx.fill(data, values)
    if suffix == ".xlsx":
        return xlsx.fill(data, values)
    raise TemplateError(f"unsupported file type: {path.name} (expected .docx or .xlsx)")


def temp_file_for(target: Path) -> Path:
    """Deterministic side-car temporary name used for atomic saves."""
    return target.with_name(f".{target.name}.tmp")


def save_atomically(target: Path, data: bytes, *, overwrite: bool = True) -> None:
    """Write ``data`` to ``target`` without ever leaving a half-written file.

    The payload is first written to a side-car temporary file in the same
    folder, then moved over the target with an atomic ``os.replace``. When
    ``overwrite`` is false the target is created only if it does not exist,
    atomically: an existing target raises ``FileExistsError`` and is never
    touched.
    """
    temp = temp_file_for(target)
    try:
        temp.write_bytes(data)
        if overwrite:
            os.replace(temp, target)
        else:
            _create_exclusive(temp, target)
    except BaseException:
        if temp.exists():
            temp.unlink()
        raise


def _create_exclusive(temp: Path, target: Path) -> None:
    """Atomically create ``target`` from ``temp``; raise if it exists."""
    try:
        os.link(temp, target)
    except FileExistsError:
        raise
    except OSError:
        # Hard links are not available everywhere. On Windows ``os.rename``
        # refuses to replace an existing target, so it is a safe fallback.
        if os.name != "nt":
            raise
        os.rename(temp, target)
    else:
        temp.unlink()


def summarize_errors(errors: list[str]) -> str:
    """Human-readable summary for the status bar / dialog."""
    if not errors:
        return ""
    return f"Ошибки ({len(errors)}):" + "".join(
        f"\n{i}. {msg}" for i, msg in enumerate(errors, 1)
    )


@dataclass(frozen=True)
class TemplateFile:
    """One loaded template kept in memory together with its fields."""

    path: Path
    data: bytes
    fields: frozenset[str]


@dataclass
class OutputPlan:
    """The pre-computed output path for every template."""

    targets: list[Path]
    errors: list[str]

    @property
    def ok(self) -> bool:
        return not self.errors


@dataclass(frozen=True)
class SaveResult:
    """Outcome of saving one template."""

    source: Path
    target: Path | None
    status: Literal["saved", "skipped", "failed"]
    error: str | None = None


@dataclass
class SaveReport:
    """All outcomes of one save operation."""

    results: list[SaveResult] = field(default_factory=list)
    output_dir: Path | None = None

    @property
    def saved_count(self) -> int:
        return sum(1 for result in self.results if result.status == "saved")

    @property
    def skipped_count(self) -> int:
        return sum(1 for result in self.results if result.status == "skipped")

    @property
    def failed_count(self) -> int:
        return sum(1 for result in self.results if result.status == "failed")

    @property
    def has_problems(self) -> bool:
        return self.skipped_count > 0 or self.failed_count > 0

    def summary(self) -> str:
        return (
            f"Сохранено: {self.saved_count}, "
            f"пропущено: {self.skipped_count}, "
            f"ошибок: {self.failed_count}"
        )


def format_report(report: SaveReport) -> str:
    """Render a save report for the report dialog."""
    lines = [report.summary(), ""]
    for result in report.results:
        if result.status == "saved":
            lines.append(f"[СОХРАНЕНО] {result.source}")
            lines.append(f"  -> {result.target}")
        elif result.status == "skipped":
            lines.append(f"[ПРОПУЩЕН] {result.source}")
            lines.append(f"  -> {result.target} (уже существует)")
        else:
            lines.append(f"[ОШИБКА] {result.source}")
            if result.target is not None:
                lines.append(f"  -> {result.target}")
            lines.append(f"  {result.error}")
        lines.append("")
    return "\n".join(lines).rstrip()


class Session:
    """Templates, shared field values, and the save workflow."""

    def __init__(
        self,
        output_dir: Path | str | None = None,
        name_mask: str = DEFAULT_NAME_MASK,
    ) -> None:
        self.output_dir = (
            Path(output_dir).expanduser()
            if output_dir not in (None, "")
            else None
        )
        self.name_mask = name_mask or DEFAULT_NAME_MASK
        self.files: list[TemplateFile] = []
        self.values: dict[str, str] = {}

    def find(self, path: Path) -> TemplateFile | None:
        """Return an already loaded file with the same resolved path."""
        resolved = Path(path).resolve()
        for item in self.files:
            if item.path.resolve() == resolved:
                return item
        return None

    def add_file(self, path: Path) -> bool:
        """Load and validate a template; return False if already present."""
        path = Path(path)
        if self.find(path) is not None:
            return False
        data = path.read_bytes()
        fields = extract_fields(path, data)
        self.files.append(TemplateFile(path, data, frozenset(fields)))
        return True

    def remove(self, paths: Iterable[Path]) -> int:
        """Remove templates by path (resolved), returning how many were removed."""
        targets = {Path(path).resolve() for path in paths}
        before = len(self.files)
        self.files = [item for item in self.files if item.path.resolve() not in targets]
        return before - len(self.files)

    def merged_fields(self) -> list[str]:
        """Sorted union of placeholder names across all templates."""
        fields: set[str] = set()
        for item in self.files:
            fields.update(item.fields)
        return sorted(fields)

    def update_values(self, values: Mapping[str, str]) -> None:
        """Replace the shared field values with the current form contents."""
        self.values = {str(name): str(value) for name, value in values.items()}

    def empty_fields(self) -> list[str]:
        """Fields whose current value is empty or whitespace-only."""
        return [
            name
            for name in self.merged_fields()
            if not self.values.get(name, "").strip()
        ]

    def resolve_output_dir(self) -> Path:
        """Configured folder, else the first template's folder."""
        if self.output_dir is not None:
            return self.output_dir
        if self.files:
            return self.files[0].path.parent
        return Path.cwd()

    def plan_outputs(self, now: datetime) -> OutputPlan:
        """Compute every target path and validate the whole batch before saving."""
        if not self.files:
            return OutputPlan([], ["Сначала добавьте файлы"])

        output_dir = self.resolve_output_dir()
        errors: list[str] = []
        if not output_dir.exists():
            errors.append(f"Папка результатов не существует: {output_dir}")
        elif not output_dir.is_dir():
            errors.append(f"Папка результатов не является папкой: {output_dir}")

        targets: list[Path] = []
        failed_names: set[int] = set()
        for index, item in enumerate(self.files):
            try:
                name = build_output_name(
                    self.name_mask, item.path, self.values, now
                )
            except NameMaskError as exc:
                errors.append(f"{item.path.name}: {exc}")
                # Placeholder target keeps the list aligned with files; it is
                # never saved because the plan already has an error.
                targets.append(output_dir / item.path.name)
                failed_names.add(index)
                continue
            targets.append(output_dir / name)

        seen: dict[str, str] = {}
        for index, (item, target) in enumerate(zip(self.files, targets)):
            if index in failed_names:
                continue
            key = os.path.normcase(str(target.resolve()))
            if key in seen:
                errors.append(
                    "Одинаковые имена результатов: "
                    f"{seen[key]} и {item.path.name} -> {target.name}"
                )
            else:
                seen[key] = item.path.name

        source_keys = {
            os.path.normcase(str(item.path.resolve())) for item in self.files
        }
        for index, target in enumerate(targets):
            if index in failed_names:
                continue
            key = os.path.normcase(str(target.resolve()))
            if key in source_keys:
                errors.append(f"Результат совпадает с исходным шаблоном: {target}")

        return OutputPlan(targets, errors)

    def save(
        self,
        plan: OutputPlan,
        *,
        overwrite: bool,
        skip_existing: bool,
        existing_targets: Iterable[Path] | None = None,
    ) -> SaveReport:
        """Fill and save every template; one failure does not stop the rest.

        Args:
            plan: Pre-computed output plan.
            overwrite: Allow replacing existing targets.
            skip_existing: Report existing targets as skipped instead of
                failed.
            existing_targets: Targets the user explicitly agreed to
                overwrite. If given, a target that was not listed can never
                be replaced, even when it appears after the confirmation.
                ``None`` keeps the legacy behaviour (any target may be
                overwritten when ``overwrite`` is true).
        """
        if plan.errors:
            raise ValueError("cannot save an output plan with errors")

        confirmed = (
            None
            if existing_targets is None
            else {_path_key(target) for target in existing_targets}
        )
        report = SaveReport(output_dir=self.resolve_output_dir())
        for item, target in zip(self.files, plan.targets):
            allow_overwrite = (
                overwrite
                and not skip_existing
                and (confirmed is None or _path_key(target) in confirmed)
            )
            if target.exists() and not allow_overwrite:
                if skip_existing:
                    report.results.append(SaveResult(item.path, target, "skipped"))
                else:
                    report.results.append(
                        SaveResult(
                            item.path, target, "failed", "файл уже существует"
                        )
                    )
                continue
            try:
                filled = fill_file(item.path, item.data, self.values)
                save_atomically(target, filled, overwrite=allow_overwrite)
            except FileExistsError:
                if skip_existing:
                    report.results.append(SaveResult(item.path, target, "skipped"))
                else:
                    report.results.append(
                        SaveResult(
                            item.path, target, "failed", "файл уже существует"
                        )
                    )
            except (TemplateError, docx.DocxError, xlsx.XlsxError, OSError) as exc:
                report.results.append(
                    SaveResult(item.path, target, "failed", str(exc))
                )
            else:
                report.results.append(SaveResult(item.path, target, "saved"))
        return report


def _path_key(path: Path) -> str:
    return os.path.normcase(str(Path(path).resolve()))
