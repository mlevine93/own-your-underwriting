"""Entry point for the "try it in your browser" page (site/try/).

The page runs this package inside the visitor's browser with Pyodide (Python compiled to WebAssembly).
Files are read from the visitor's own disk into memory and handed straight to `run()`; nothing is sent
anywhere. This module has no web framework and no file or network access: bytes in, JSON + xlsx bytes out.
"""

from __future__ import annotations

import json
from datetime import date

from .header import display_name
from .pipeline import process, to_workbook
from .review import build_mapping, review_payload, split_overrides


def run(rent_roll: tuple[bytes, str] | None, t12: tuple[bytes, str] | None, as_of: str | None = None,
        overrides: str | None = None) -> tuple[str, bytes | None]:
    """(review JSON, workbook bytes). Same steps as the web app's /api/review and /process.

    `overrides` is the review screen's JSON (T-12 line -> category, plus "__units__": unit -> status).
    Errors a user can fix (unreadable file, bad date) come back as {"error": "..."} with no workbook."""
    try:
        line_overrides, unit_status = split_overrides(overrides)
        mapping = build_mapping(None, line_overrides)
        report = process(rent_roll=rent_roll, t12=t12, as_of=date.fromisoformat(as_of) if as_of else None,
                         mapping=mapping, unit_status=unit_status)
    except (ValueError, json.JSONDecodeError) as e:
        return json.dumps({"error": str(e)}), None
    payload = review_payload(report)
    payload["property"] = _property_name(report)
    return json.dumps(payload), to_workbook(report)


def _property_name(report) -> str | None:
    for part in (report.rent_roll, report.t12):
        if part is not None and part.property_name:
            return display_name(part.property_name[0])
    return None


def scrub(file: tuple[bytes, str], names: str | None = None) -> tuple[str, bytes | None]:
    """Shape-only scrub for the "worst export" bounty: (notes JSON, scrubbed file bytes). Runs in the visitor's tab,
    so the real file never leaves their computer. Same tool as `oyu-scrub --shape-only`; the hidden factor is drawn
    here and never returned. A file that can't be scrubbed comes back as {"error": "..."} with no bytes."""
    from .scrub import scrub_file, scrubbed_name

    data, name = file
    extra = [n.strip() for n in (names or "").split(",") if n.strip()]
    try:
        res = scrub_file(bytes(data), name, extra, shape_only=True)
    except ValueError as e:
        return json.dumps({"error": str(e)}), None
    return json.dumps({"name": scrubbed_name(name), "notes": res.notes, "numbers_ok": res.numbers_ok,
                       "kept": res.kept_text_columns[:20]}), res.data
