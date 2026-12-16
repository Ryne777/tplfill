"""Entry points: ``python -m tplfill`` and the frozen-exe launcher."""

from __future__ import annotations

import runpy
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def test_python_m_tplfill_calls_main(monkeypatch):
    from tplfill import gui

    calls = []
    monkeypatch.setattr(gui, "main", lambda: calls.append(True))
    runpy.run_module("tplfill", run_name="__main__")
    assert calls == [True]


def test_launcher_calls_main(monkeypatch):
    from tplfill import gui

    calls = []
    monkeypatch.setattr(gui, "main", lambda: calls.append(True))
    runpy.run_path(str(ROOT / "scripts" / "launch_gui.py"), run_name="__main__")
    assert calls == [True]
