"""Uploads stay in memory: nothing is written to disk, and oversized requests get a plain 413.

Starlette's default writes any uploaded file over 1 MB to a temp file. These tests send files well
over 1 MB and fail if any temp file rolls over to disk, in both the self-host and the hosted app.
"""

from __future__ import annotations

import tempfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from oyu import web as core

SAMPLES = Path(__file__).resolve().parent.parent / "samples"
RR_BYTES = (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()
FIVE_MB = 5 * 1024 * 1024


@pytest.fixture
def no_disk(monkeypatch):
    """Record every time an upload would be moved from memory to a temp file on disk."""
    rollovers: list[int] = []
    real = tempfile.SpooledTemporaryFile.rollover

    def rollover(self):
        rollovers.append(1)
        return real(self)

    monkeypatch.setattr(tempfile.SpooledTemporaryFile, "rollover", rollover)
    return rollovers


def big_mapping() -> tuple[str, tuple[str, bytes]]:
    # A 5 MB mapping CSV: a valid header row, then blank lines. Large enough that Starlette's default would spool it.
    return ("mapping", ("big-mapping.csv", b"type,match,category\n" + b"\n" * FIVE_MB))


def test_self_host_upload_over_1mb_never_touches_disk(no_disk):
    c = TestClient(core.app)
    r = c.post("/api/review", files=[("rent_roll", ("larkspur-flats-rent-roll.xlsx", RR_BYTES)), big_mapping()])
    assert r.status_code == 200, r.text
    assert no_disk == []


def test_self_host_oversized_upload_gets_plain_413():
    c = TestClient(core.app)
    too_big = b"x" * (core.MAX_REQUEST_BYTES + 1)
    r = c.post("/api/review", files=[("rent_roll", ("huge.xlsx", too_big))])
    assert r.status_code == 413
    assert "too large" in r.json()["detail"] and "MB" in r.json()["detail"]


def test_oversized_body_without_content_length_is_refused():
    """A chunked upload has no Content-Length; the cap still holds because bytes are counted as they arrive."""
    c = TestClient(core.app)
    chunk = b"x" * (1024 * 1024)
    n = core.MAX_REQUEST_BYTES // len(chunk) + 2
    r = c.post("/api/review", content=(chunk for _ in range(n)),
               headers={"Content-Type": "multipart/form-data; boundary=zzz"})
    assert r.status_code == 413


def test_single_file_over_the_per_file_limit_still_gets_413():
    c = TestClient(core.app)
    r = c.post("/api/review", files=[("rent_roll", ("big.xlsx", b"x" * (core.MAX_BYTES + 1)))])
    assert r.status_code == 413
    assert "big.xlsx" in r.json()["detail"]


def test_hosted_upload_over_1mb_never_touches_disk(tmp_path, no_disk):
    pytest.importorskip("sqlalchemy")
    from tests.test_hosted import signup, make_settings
    from oyu.hosted.app import create_app

    app = create_app(make_settings(tmp_path))
    c = signup(app)
    r = c.post("/api/review", files=[("rent_roll", ("larkspur-flats-rent-roll.xlsx", RR_BYTES)), big_mapping()])
    assert r.status_code == 200, r.text
    assert no_disk == []
    too_big = b"x" * (core.MAX_REQUEST_BYTES + 1)
    assert c.post("/api/review", files=[("rent_roll", ("huge.xlsx", too_big))]).status_code == 413
