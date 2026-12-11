"""Entry point for the packaged app (PyInstaller runs this file). All the logic is in oyu/desktop.py."""

import sys

from oyu.desktop import main

if __name__ == "__main__":
    sys.exit(main())
