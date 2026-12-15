"""Build the double-click app with PyInstaller: dist/OwnYourUnderwriting/OwnYourUnderwriting(.exe).

    pip install ".[ai]" "pyinstaller==6.22.3"
    python packaging/windows/build.py

Works on Windows (the real target) and on Linux/macOS (used to check the packaging in CI). The Windows
installer (installer.iss, Inno Setup) wraps the folder this makes. One folder, not one file: a one-file
exe unpacks itself to a temp folder on every start, which is slower and trips antivirus more often.
"""

from __future__ import annotations

import sys
from pathlib import Path

import PyInstaller.__main__

# The app imports these only when a feature is used (IC memo, deck, the optional AI reader), so PyInstaller would
# quietly leave out any that aren't installed here and the feature would fail on the user's computer. Stop instead.
NEEDED = {"docx": "python-docx", "pptx": "python-pptx", "pdfminer": "pdfminer.six", "anthropic": "anthropic (pip install \".[ai]\")"}
for mod, pkg in NEEDED.items():
    try:
        __import__(mod)
    except ImportError:
        sys.exit(f"Can't build: {pkg} isn't installed, and the app needs it. Run: pip install \".[ai]\" pyinstaller")

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent

args = [
    str(HERE / "launcher.py"),
    "--name", "OwnYourUnderwriting",
    "--onedir",
    "--console",  # the window says where the app is running; closing it stops the app
    "--noconfirm",
    "--clean",
    "--icon", str(HERE / "oyu.ico"),
    "--paths", str(ROOT),  # find the oyu package from this checkout, installed or not
    "--distpath", str(ROOT / "dist"),
    "--workpath", str(ROOT / "build" / "pyinstaller"),
    "--specpath", str(ROOT / "build"),
    # uvicorn and the PDF reader load parts of themselves by name, which PyInstaller can't see.
    "--collect-submodules", "uvicorn",
    "--collect-data", "pdfminer",
    "--collect-data", "docx",
    "--collect-data", "pptx",
    "--hidden-import", "python_multipart",
    "--hidden-import", "multipart",
    # Not used by the desktop app; keeps the hosted version's billing and database code out of the bundle.
    "--exclude-module", "oyu.hosted",
    "--exclude-module", "stripe",
    "--exclude-module", "sqlalchemy",
    "--exclude-module", "tkinter",
    # Dev tools that can get pulled in from the build machine's Python; the app never uses them.
    "--exclude-module", "pytest",
    "--exclude-module", "mypy",
    "--exclude-module", "numpy",
]
if sys.platform == "win32":
    args += ["--version-file", str(ROOT / "build" / "version-info.txt")]
    from oyu import __version__

    nums = [int(x) for x in __version__.split(".")[:3] if x.isdigit()] + [0, 0, 0, 0]
    v = tuple(nums[:4])
    (ROOT / "build").mkdir(exist_ok=True)
    (ROOT / "build" / "version-info.txt").write_text(f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={v}, prodvers={v}),
  kids=[StringFileInfo([StringTable('040904B0', [
    StringStruct('ProductName', 'Own Your Underwriting'),
    StringStruct('FileDescription', 'Own Your Underwriting'),
    StringStruct('FileVersion', '{__version__}'),
    StringStruct('ProductVersion', '{__version__}'),
    StringStruct('LegalCopyright', 'AGPL-3.0-only')])]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])]
)""")

PyInstaller.__main__.run(args)
