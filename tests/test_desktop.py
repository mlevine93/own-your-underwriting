"""The double-click app (oyu/desktop.py): local-only, routes files to the command line, never writes into its own folder."""

from __future__ import annotations

import socket
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu import desktop

SAMPLES = Path(__file__).resolve().parent.parent / "samples"


def test_listens_on_this_computer_only():
    assert desktop.HOST == "127.0.0.1"


def test_launcher_options_start_the_app_and_anything_else_goes_to_the_command_line():
    assert desktop._desktop_args([])
    assert desktop._desktop_args(["--no-browser", "--port", "9000"])
    assert desktop._desktop_args(["--port=9000"])
    assert not desktop._desktop_args(["rent-roll.xlsx"])
    assert not desktop._desktop_args(["--rent-roll", "rr.xlsx"])
    assert not desktop._desktop_args(["--export-mapping", "m.csv"])


def test_a_busy_port_falls_back_to_a_free_one():
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        s.listen()
        busy = s.getsockname()[1]
        port = desktop.pick_port(busy)
        assert port != busy and desktop._port_free(port)


def test_dropped_files_make_a_workbook_next_to_them(tmp_path):
    rr, t12 = tmp_path / "larkspur-flats-rent-roll.xlsx", tmp_path / "larkspur-flats-t12.xlsx"
    rr.write_bytes((SAMPLES / rr.name).read_bytes())
    t12.write_bytes((SAMPLES / t12.name).read_bytes())
    (tmp_path / "underwriting.xlsx").write_bytes(b"someone else's file")  # never overwritten
    assert desktop.main([str(rr), str(t12)]) == 0
    out = tmp_path / "underwriting (2).xlsx"
    assert "Model Link" in load_workbook(out).sheetnames
    assert (tmp_path / "underwriting.xlsx").read_bytes() == b"someone else's file"


class _Stdin:
    """A stand-in for sys.stdin: a terminal or not, and what input() hits when it reads."""

    def __init__(self, tty: bool, error: type[BaseException] | None = None):
        self.closed, self._tty, self._error = False, tty, error

    def isatty(self) -> bool:
        return self._tty

    def readline(self) -> str:
        if self._error:
            raise self._error
        return "\n"


def _drop(tmp_path):
    rr = tmp_path / "larkspur-flats-rent-roll.xlsx"
    rr.write_bytes((SAMPLES / rr.name).read_bytes())
    return [str(rr)]


@pytest.mark.parametrize("stdin", [None, _Stdin(tty=False), _Stdin(tty=True, error=EOFError), _Stdin(tty=True, error=OSError)])
def test_dropped_files_with_no_console_exit_cleanly(tmp_path, monkeypatch, stdin):
    """Dropped on the icon with no console: no Enter prompt crash, the command's own exit code, workbook written."""
    monkeypatch.setattr(desktop.sys, "frozen", True, raising=False)
    monkeypatch.setattr(desktop.sys, "stdin", stdin)
    assert desktop.main(_drop(tmp_path)) == 0
    assert len(list(tmp_path.glob("*.xlsx"))) == 2  # the rent roll and the new workbook


def test_dropped_files_with_a_console_wait_for_enter(tmp_path, monkeypatch):
    asked = []
    monkeypatch.setattr(desktop.sys, "frozen", True, raising=False)
    monkeypatch.setattr(desktop.sys, "stdin", _Stdin(tty=True))
    monkeypatch.setattr("builtins.input", lambda prompt="": asked.append(prompt) or "")
    assert desktop.main(_drop(tmp_path)) == 0
    assert asked and "Press Enter" in asked[0]
