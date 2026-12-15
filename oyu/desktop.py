"""Double-click app: start the web app on this computer and open it in the browser.

This is what the Windows installer runs (and `oyu-app` anywhere else). It binds to 127.0.0.1 only, so
nothing on the network can reach it, and it uses the same in-memory web app as `uvicorn oyu.web:app`:
files are read in memory and never saved. Close the window (or press Ctrl+C) to stop it.

Given file paths instead (e.g. files dropped on the app's icon), it runs the command line, `oyu`, on them.
"""

from __future__ import annotations

import argparse
import json
import socket
import sys
import threading
import time
import urllib.request
import webbrowser
from pathlib import Path

from . import __version__

HOST = "127.0.0.1"  # never 0.0.0.0: the desktop app is for this computer only
PREFERRED_PORT = 8765


def _our_app_on(port: int) -> bool:
    """True when Own Your Underwriting is already answering on this port (a second double-click)."""
    try:
        with urllib.request.urlopen(f"http://{HOST}:{port}/health", timeout=1) as r:
            return bool(json.load(r).get("ok"))
    except Exception:
        return False


def _port_free(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind((HOST, port))
            return True
        except OSError:
            return False


def pick_port(preferred: int = PREFERRED_PORT) -> int:
    if _port_free(preferred):
        return preferred
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((HOST, 0))
        return s.getsockname()[1]


def _wait_until_up(port: int, timeout: float = 30.0) -> bool:
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        if _our_app_on(port):
            return True
        time.sleep(0.2)
    return False


def _desktop_args(argv: list[str]) -> bool:
    """True when argv holds only this launcher's own options (--port N, --no-browser, --help)."""
    i = 0
    while i < len(argv):
        if argv[i] in ("--no-browser", "-h", "--help"):
            i += 1
        elif argv[i] in ("--port", "--workspace"):
            i += 2
        elif argv[i].startswith(("--port=", "--workspace=")):
            i += 1
        else:
            return False
    return True


def _free_name(folder: Path, name: str = "underwriting.xlsx") -> Path:
    out = folder / name
    n = 2
    while out.exists():
        out = folder / f"{Path(name).stem} ({n}){Path(name).suffix}"
        n += 1
    return out


def _run_cli(argv: list[str]) -> int:
    """Files or `oyu` options given: run the command line. Files dropped on the icon arrive as bare paths; the
    workbook then goes next to them (never into the program folder), and the window waits so it can be read."""
    from .cli import main as cli

    dropped = all(not a.startswith("-") for a in argv) and all(Path(a).is_file() for a in argv)
    if dropped:
        argv = [*argv, "--out", str(_free_name(Path(argv[0]).resolve().parent))]
    try:
        code = cli(argv)
    except SystemExit as e:  # argparse errors
        code = e.code if isinstance(e.code, int) else 2
    if dropped and getattr(sys, "frozen", False):
        _pause()
    return code


def _pause() -> None:
    """Hold the window open so the result can be read. With no console attached (stdin missing, closed or not a
    terminal) there is no window to hold and nobody to press Enter, so skip it: the workbook is already written,
    and the exit code must stay the command's own, not a crash."""
    stdin = sys.stdin
    try:
        if stdin is None or stdin.closed or not stdin.isatty():
            return
        input("\nPress Enter to close this window.")
    except (EOFError, OSError, RuntimeError, ValueError, KeyboardInterrupt):
        pass


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if not _desktop_args(argv):
        return _run_cli(argv)
    p = argparse.ArgumentParser(prog="oyu-app", description="Start Own Your Underwriting on this computer and open it in your browser.")
    p.add_argument("--port", type=int, default=None, help=f"Port to use (default {PREFERRED_PORT}, or any free one)")
    p.add_argument("--no-browser", action="store_true", help="Don't open the browser (for testing)")
    p.add_argument("--workspace", help="Turn on saved deals, kept in this folder (off by default: nothing is saved)")
    a = p.parse_args(argv)
    import os

    from .deals import DESKTOP_ENV, ENV, saved_workspace

    os.environ[DESKTOP_ENV] = "1"  # lets the page offer the saved-deals on/off switch (this computer only)
    if a.workspace:
        os.environ[ENV] = str(Path(a.workspace).expanduser().resolve())
    elif not os.environ.get(ENV):
        remembered = saved_workspace()  # turned on from the page on an earlier run
        if remembered is not None and remembered.is_dir():
            os.environ[ENV] = str(remembered)

    if a.port is None and _our_app_on(PREFERRED_PORT):
        url = f"http://{HOST}:{PREFERRED_PORT}/"
        print(f"Own Your Underwriting is already running: {url}")
        if not a.no_browser:
            webbrowser.open(url)
        return 0
    port = a.port or pick_port()
    url = f"http://{HOST}:{port}/"

    import uvicorn

    from .web import app

    # access_log off: same as the Docker image. Files are never written to disk.
    server = uvicorn.Server(uvicorn.Config(app, host=HOST, port=port, access_log=False, log_level="warning"))
    if not a.no_browser:
        threading.Thread(target=lambda: _wait_until_up(port) and webbrowser.open(url), daemon=True).start()
    print(f"Own Your Underwriting {__version__}")
    print(f"Running on this computer only: {url}")
    print("Your files are read in memory and never saved. Close this window to stop.")
    if os.environ.get(ENV):
        print(f"Saved deals are on: only workbooks you choose to save are kept, in {os.environ[ENV]}")
    server.run()
    return 0


if __name__ == "__main__":
    sys.exit(main())
