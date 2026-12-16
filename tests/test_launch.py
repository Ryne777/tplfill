"""Real-process launch checks for ``python -m tplfill`` and the built exe.

These tests open the actual Tk window for a few seconds and close it again.
They need an interactive Windows session; on other platforms they are
skipped.
"""

from __future__ import annotations

import ctypes
import subprocess
import sys
import time
from ctypes import wintypes
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
EXE = ROOT / "dist" / "tplfill.exe"
TITLE = "Заполнение шаблонов"

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="Windows GUI launch check"
)


def _window_titles() -> list[str]:
    titles: list[str] = []
    user32 = ctypes.windll.user32
    callback_type = ctypes.WINFUNCTYPE(
        wintypes.BOOL, wintypes.HWND, wintypes.LPARAM
    )

    def callback(hwnd, _lparam):
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        buffer = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buffer, length + 1)
        titles.append(buffer.value)
        return True

    user32.EnumWindows(callback_type(callback), 0)
    return titles


def _wait_for_window(proc: subprocess.Popen, timeout: float = 15.0) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if proc.poll() is not None:
            return False
        if TITLE in _window_titles():
            return True
        time.sleep(0.2)
    return False


def _failure(proc: subprocess.Popen) -> str:
    try:
        _, stderr = proc.communicate(timeout=1)
    except subprocess.TimeoutExpired:
        proc.kill()
        _, stderr = proc.communicate()
    return stderr.decode("utf-8", errors="replace")


def _stop(proc: subprocess.Popen) -> None:
    if proc.poll() is None:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(timeout=5)


def test_python_m_tplfill_opens_window():
    proc = subprocess.Popen(
        [sys.executable, "-m", "tplfill"],
        cwd=ROOT,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    try:
        assert _wait_for_window(proc), (
            f"python -m tplfill did not open a window; stderr: {_failure(proc)}"
        )
    finally:
        _stop(proc)


@pytest.mark.skipif(not EXE.exists(), reason="dist/tplfill.exe has not been built")
def test_built_exe_opens_window():
    proc = subprocess.Popen([str(EXE)])
    try:
        assert _wait_for_window(proc), "dist/tplfill.exe did not open a window"
    finally:
        if proc.poll() is None:
            subprocess.run(
                ["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                capture_output=True,
            )
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(timeout=5)
