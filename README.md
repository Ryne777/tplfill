# tplfill

Десктопное приложение (Tkinter) для заполнения шаблонов `.docx` и `.xlsx`.

Шаблоны содержат плейсхолдеры вида `{{имя_поля}}`. Приложение:

1. загружает один или несколько шаблонов;
2. находит все плейсхолдеры во всех файлах и объединяет их в один общий список;
3. значения вводят один раз;
4. сохраняет каждый шаблон новой датированной копией рядом с исходником:
   `<имя_шаблона>_ГГГГ-ММ-ДД_ЧЧ-ММ.ext` (существующий файл перезаписывается,
   запись атомарная — через временный файл).

Оффлайн, только стандартная библиотека Python, внешних зависимостей нет.

## Запуск

Требуется Python 3.15 и [uv](https://docs.astral.sh/uv/).

```powershell
# из корня проекта
uv run python -m tplfill
```

## Тесты

```powershell
uv run pytest
```

## Сборка exe (Windows)

PyInstaller — dev-зависимость, в готовый exe не входит.

```powershell
uv run python scripts/build_exe.py
```

Результат — `dist\tplfill.exe`: один файл, без консольного окна;
Python на целевой машине не требуется. Запуск:

```powershell
dist\tplfill.exe
```

## Структура

- `src/tplfill/docx.py` — извлечение/замена `{{полей}}` в .docx (все word/*.xml части);
- `src/tplfill/xlsx.py` — то же для .xlsx (sharedStrings + inline-строки листов);
- `src/tplfill/gui.py` — GUI + атомарное сохранение;
- `scripts/launch_gui.py` — точка входа для PyInstaller;
- `scripts/build_exe.py` — сборка `dist\tplfill.exe`;
- `tests/` — тесты (34 шт.).
