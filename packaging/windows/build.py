"""Build the double-click app with PyInstaller: dist/OwnYourUnderwriting/OwnYourUnderwriting(.exe).

    pip install ".[ai]" "pyinstaller==6.22.3"
    python packaging/windows/build.py

Works on Windows (the real target) and on Linux/macOS (used to check the packaging in CI). The Windows
installer (installer.iss, Inno Setup) wraps the folder this makes. One folder, not one file: a one-file
exe unpacks itself to a temp folder on every start, which is slower and trips antivirus more often.

On Windows it then copies Tesseract (the free OCR program that reads scanned PDFs, Apache-2.0) into
dist/OwnYourUnderwriting/tesseract/, so scans work right after install with nothing else to set up. It takes
Tesseract from OYU_TESSERACT_DIR, or from C:\\Program Files\\Tesseract-OCR (where `choco install tesseract`
puts the UB Mannheim build). Set OYU_REQUIRE_TESSERACT=1 to fail the build when it isn't there (CI does).
"""

from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

import PyInstaller.__main__

# The app imports these only when a feature is used (IC memo, deck, the optional AI reader), so PyInstaller would
# quietly leave out any that aren't installed here and the feature would fail on the user's computer. Stop instead.
NEEDED = {"docx": "python-docx", "pptx": "python-pptx", "pdfminer": "pdfminer.six", "pypdfium2": "pypdfium2", "anthropic": "anthropic (pip install \".[ai]\")"}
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
    # pypdfium2 (renders scanned pages for OCR) ships the PDFium library as a binary next to its Python code.
    "--collect-all", "pypdfium2",
    "--collect-all", "pypdfium2_raw",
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


def bundle_tesseract(app_dir: Path) -> None:
    """Copy tesseract.exe, the libraries it loads, English language data and the license notices next to the app.
    Only English: the reports we read are English, and every extra language is ~15 MB."""
    src = Path(os.environ.get("OYU_TESSERACT_DIR") or Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR")
    if not (src / "tesseract.exe").exists():
        msg = f"Tesseract not found in {src}: the app will build, but reading scanned PDFs needs Tesseract installed separately."
        if os.environ.get("OYU_REQUIRE_TESSERACT"):
            raise SystemExit(msg)
        print("WARNING:", msg)
        return
    dst = app_dir / "tesseract"
    if dst.exists():
        shutil.rmtree(dst)
    (dst / "tessdata").mkdir(parents=True)
    shutil.copy2(src / "tesseract.exe", dst)
    for dll in src.glob("*.dll"):
        shutil.copy2(dll, dst)
    for name in ("eng.traineddata", "osd.traineddata"):
        if (src / "tessdata" / name).exists():
            shutil.copy2(src / "tessdata" / name, dst / "tessdata")
    if not (dst / "tessdata" / "eng.traineddata").exists():
        raise SystemExit(f"{src} has no tessdata/eng.traineddata (English language data)")
    # oyu/ocr.py asks for "tsv" output, a config file in tessdata/configs: without it Tesseract prints nothing.
    if not (src / "tessdata" / "configs" / "tsv").exists():
        raise SystemExit(f"{src} has no tessdata/configs/tsv (needed for word positions)")
    shutil.copytree(src / "tessdata" / "configs", dst / "tessdata" / "configs")
    if (src / "doc").exists():
        shutil.copytree(src / "doc", dst / "doc")  # Tesseract's own license, authors and its libraries' notices
    shutil.copy2(HERE / "TESSERACT-NOTICE.txt", dst)
    size = sum(p.stat().st_size for p in dst.rglob("*") if p.is_file()) / 1e6
    print(f"bundled Tesseract from {src} into {dst} ({size:.0f} MB)")


if sys.platform == "win32":
    bundle_tesseract(ROOT / "dist" / "OwnYourUnderwriting")
