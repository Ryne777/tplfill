"""Entry point for the frozen GUI executable.

PyInstaller cannot run ``python -m tplfill`` directly, so this script
imports the GUI and starts it as a regular application entry point.
"""

from tplfill.gui import main

if __name__ == "__main__":
    main()
