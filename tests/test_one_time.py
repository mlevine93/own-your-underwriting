"""One-time / non-recurring T-12 lines (Dec 16): a category the user picks on review or in a mapping file.

A line set aside as one-time is left out of NOI and everything built on it (Quick Underwrite, Pro Forma), is shown on
its own on the Operating Statement, is still counted in the tie-out to the file's own printed totals, and always gets a
warning. Expected values come from samples/wrenfield-commons/expected.json and ANSWER_KEY.md (the insurance claim
proceeds of $48,500 in other income and the $51,200 storm damage repairs), not from running the parser."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from oyu.coa import CATEGORY_GROUP
from oyu.pipeline import process
from oyu.review import build_mapping, review_payload
from oyu.workbook import build
from test_workbook import SOFFICE, needs_lo, recalculated

ROOT = Path(__file__).resolve().parents[1]
WREN = ROOT / "samples" / "wrenfield-commons"
EXP = json.loads((WREN / "expected.json").read_text())
_OT = EXP["t12"]["one_time_items"]  # ANSWER_KEY.md: one-time items an analyst should catch
CLAIM, STORM = _OT["Insurance Claim Proceeds"], _OT["Storm Damage Repairs"]
_ = SOFFICE


def wren(name: str) -> tuple[bytes, str]:
    p = WREN / f"wrenfield-commons-{name}"
    return p.read_bytes(), p.name


def run(**overrides):
    m = build_mapping(None, json.dumps(overrides) if overrides else None)
    return process(rent_roll=wren("rent-roll.xlsx"), t12=wren("t12.xlsx"), mapping=m)


def metric(report, name):
    return next(x.value for _, x in report.metrics if x.name == name)


def test_category_exists_and_is_not_income_or_expense():
    assert CATEGORY_GROUP["one_time"] == "one_time"
    assert "one_time" in {c["key"] for c in review_payload(run())["categories"]}


def test_one_time_lines_leave_noi_but_still_tie_to_the_file():
    t = EXP["t12"]
    base = run()
    rep = run(**{"Insurance Claim Proceeds": "one_time", "Storm Damage Repairs": "one_time"})
    assert metric(base, "NOI (T-12)") == pytest.approx(t["noi"])
    assert metric(rep, "Total income (T-12)") == pytest.approx(t["total_income"] - CLAIM)
    assert metric(rep, "Total operating expenses (T-12)") == pytest.approx(t["total_expenses"] - STORM)
    assert metric(rep, "NOI (T-12)") == pytest.approx(t["noi"] - CLAIM + STORM)
    assert metric(rep, "One-time income set aside (T-12)") == pytest.approx(CLAIM)
    assert metric(rep, "One-time expenses set aside (T-12)") == pytest.approx(STORM)
    # The file's own printed totals still tie: no errors, and the tie-out says the set-aside lines were counted.
    assert not rep.errors, [f.message for f in rep.errors]
    ties = [f.message for f in rep.flags if f.source == "t12" and "ties to the file's own total" in f.message]
    assert len(ties) == 3 and all("2 one-time line(s)" in m for m in ties)


def test_every_one_time_line_is_flagged():
    rep = run(**{"Insurance Claim Proceeds": "one_time", "Storm Damage Repairs": "one_time"})
    warn = [f for f in rep.flags if f.severity == "warning" and "set aside as one-time" in f.message]
    assert {f.message.split("'")[1] for f in warn} == {"Insurance Claim Proceeds", "Storm Damage Repairs"}
    assert all(f.ref for f in warn)
    lines = {l["label"]: l for l in review_payload(rep)["lines"]}
    assert lines["Storm Damage Repairs"]["needs_review"] and "one-time" in lines["Storm Damage Repairs"]["flag"]


def test_a_mapping_file_can_set_a_line_aside():
    csv = f"type,match,category\nline,Insurance Claim Proceeds,one_time\n".encode()
    m = build_mapping((csv, "map.csv"), None)
    rep = process(rent_roll=wren("rent-roll.xlsx"), t12=wren("t12.xlsx"), mapping=m)
    assert metric(rep, "One-time income set aside (T-12)") == pytest.approx(CLAIM)


@needs_lo
def test_workbook_recalculates_with_one_time_lines():
    rep = run(**{"Insurance Claim Proceeds": "one_time", "Storm Damage Repairs": "one_time"})
    book = build(rep)
    wb = recalculated(book.save(with_cache=False))
    wrong = []
    for title, cache in book.cache.items():
        for ref, want in cache.items():
            got = wb[title][ref].value
            if want in ("", None) and got in ("", None):
                continue
            if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(want - got) <= 1e-6 * max(1.0, abs(want)):
                continue
            if hasattr(got, "date") or want == got:
                continue
            wrong.append((title, ref, want, got))
    assert not wrong, wrong[:10]
    os_ = wb["Operating Statement"]
    rows = {r[0].value: r for r in os_.iter_rows(min_row=6) if r[0].value}
    noi = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}["NOI (T-12)"]
    assert noi == pytest.approx(EXP["t12"]["noi"] - CLAIM + STORM, abs=0.01)
    assert "One-time income" in rows and "One-time expenses" in rows
    ties = [r for r in os_.iter_rows(min_row=6) if r[8].value in ("Ties", "DOES NOT TIE")]
    assert len(ties) == 3 and all(r[8].value == "Ties" for r in ties)
    qu = {r[0].value: r[1].value for r in wb["Quick Underwrite"].iter_rows() if r[0].value}
    assert qu["Underwritten NOI"] == pytest.approx(EXP["t12"]["noi"] - CLAIM + STORM, abs=0.01)
