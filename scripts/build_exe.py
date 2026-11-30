"""Build the standalone Windows executable with PyInstaller.

Usage (from the project root):

    uv run python scripts/build_exe.py

The result is ``dist/tplfill.exe`` (single file, no console window).
PyInstaller is a dev-only dependency; the executable does not need Python
installed on the target machine.
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main() -> int:
    args = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--onefile",
        "--windowed",
        "--name",
        "tplfill",
        "--distpath",
        str(ROOT / "dist"),
        "--workpath",
        str(ROOT / "build" / "pyinstaller"),
        "--specpath",
        str(ROOT / "build"),
        str(ROOT / "scripts" / "launch_gui.py"),
    ]
    return subprocess.call(args, cwd=ROOT)


if __name__ == "__main__":
    raise SystemExit(main())
