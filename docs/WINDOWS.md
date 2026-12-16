# Windows app

For analysts who can't (or would rather not) install Python. One installer, a Start menu shortcut, and the
same web app you'd get from `uvicorn oyu.web:app`, running on your own computer.

## Install

1. Get `OwnYourUnderwriting-Setup-<version>.exe`. Until releases are published, it's the `windows-installer`
   artifact on the latest run of the "windows app" workflow (repo collaborators only).
2. Double-click it. It installs for your Windows user only: no admin rights, so no IT ticket.
   It goes into `%LOCALAPPDATA%\Programs\Own Your Underwriting`.
3. Windows may show "Windows protected your PC". The installer isn't code-signed yet (signing needs a
   paid certificate). Click **More info**, then **Run anyway**. Only do this for a file you got from us.
4. Open **Own Your Underwriting** from the Start menu (or the desktop shortcut, if you ticked it).

## Use it

- A small black window opens and your browser opens the app. The window says the address
  (`http://127.0.0.1:8765/`). Keep the window open while you work; close it to stop the app.
- The app listens on `127.0.0.1` only, so nobody else on your network can reach it. Files are read in
  memory and never saved. Nothing runs in the background and nothing starts with Windows.
- Opening it a second time while it's running just opens the browser again.
- Drop a rent roll and a T-12 onto the app's icon (or desktop shortcut) to skip the browser: the workbook
  is written next to your files as `underwriting.xlsx` (or `underwriting (2).xlsx` if that name is taken).
  The T-12 is the file whose name says t12, ttm, operating or statement.
- Scanned PDFs (a picture of a report, no text in it) work out of the box: the app ships with Tesseract, the free
  OCR program, and reads them on your computer. Nothing is sent anywhere. See docs/SCANNED.md.
- Sample files are in the Start menu under **Sample files**.

## Uninstall

Settings > Apps > Installed apps > Own Your Underwriting > Uninstall. It removes the program folder and the
shortcuts. Your workbooks stay where you saved them.

## How it's built and tested

- `oyu/desktop.py` starts the web app on 127.0.0.1 (port 8765, or any free one) and opens the browser.
- `packaging/windows/build.py` bundles it with PyInstaller (one folder, Python included).
  `packaging/windows/installer.iss` wraps that folder in an Inno Setup installer.
- `.github/workflows/windows.yml` runs on a clean Windows machine: the test suite, the build, a smoke test of
  the built app (`packaging/windows/smoke_test.py`: the sample deal through the web app, the command line
  and the PDF reader, NOI checked against `samples/expected.json`), then installs it, runs the same smoke
  test against the installed copy, and uninstalls it.
- Tesseract: the workflow installs the UB Mannheim build with Chocolatey, and `build.py` copies `tesseract.exe`,
  its DLLs, English language data and license notices into `tesseract\` next to the app (OYU_REQUIRE_TESSERACT=1
  makes a missing copy a failed build). Before the install test the system copy is uninstalled, so the smoke
  test's scanned T-12 proves the installed app reads scans with its own copy. `oyu/ocr.py` looks for that
  folder first when running as the app and points TESSDATA_PREFIX at its language data.

## Not done yet

- Code signing (removes the SmartScreen warning; needs a certificate, a paid decision).
- Published releases with the installer attached (a public step).
- Auto-update. For now, install the new version over the old one.
- macOS app.
