"""The double-click app (oyu/desktop.py): local-only, routes files to the command line, never writes into its own folder."""

from __future__ import annotations

import socket
from pathlib import Path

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
