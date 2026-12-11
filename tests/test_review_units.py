"""Fixing a rent roll unit's status on the review screen. Made-up rows; numbers worked out by hand."""

from __future__ import annotations

import json

import pytest
from fastapi.testclient import TestClient

from oyu.pipeline import process
from oyu.web import app

ROWS = "\n".join([
    "Rent Roll as of 11/30/2026",
    "Unit,Market Rent,Rent,Status",
    "101,1000,1000,Occupied",
    "102,1000,950,Occupied",
    "103,1000,,Vacant",
    "104,1000,,Hold",  # a status word we don't know
]).encode()


def test_hand_set_status_wins_and_is_listed():
    r = process(rent_roll=(ROWS, "rr.csv"), unit_status={"104": "non_revenue", "102": "vacant"})
    m = r.rent_roll.result.metric
    assert m("Occupied units") == 1 and m("Vacant units") == 2 and m("Non-revenue units (model/down)") == 1
    msgs = [f.message for f in r.flags]
    assert any("Unit 104: status set to non-revenue on the review screen (the file says 'Hold')" in x for x in msgs)
    assert not any("'Hold' not recognized" in x for x in msgs)  # the hand-set status replaces the warning


def test_status_for_a_unit_not_in_the_file_is_a_warning():
    r = process(rent_roll=(ROWS, "rr.csv"), unit_status={"999": "vacant"})
    assert any(f.severity == "warning" and "no unit 999" in f.message for f in r.flags)


def test_bad_status_is_refused():
    with pytest.raises(ValueError, match="should be one of"):
        process(rent_roll=(ROWS, "rr.csv"), unit_status={"101": "leased"})


def test_review_screen_lists_units_and_takes_statuses():
    c = TestClient(app)
    d = c.post("/api/review", files={"rent_roll": ("rr.csv", ROWS)}).json()
    units = {u["unit"]: u for u in d["units"]}
    assert units["104"]["needs_review"] and units["104"]["status"] == "unknown" and units["104"]["raw_status"] == "Hold"
    assert not units["101"]["needs_review"]
    ov = json.dumps({"__units__": {"104": "vacant"}})
    d2 = c.post("/api/review", files={"rent_roll": ("rr.csv", ROWS)}, data={"overrides": ov}).json()
    assert {u["unit"]: u["status"] for u in d2["units"]}["104"] == "vacant"
    kpi = {k["name"]: k["value"] for k in d2["summary"]}
    assert kpi["Physical occupancy"] == pytest.approx(2 / 4)
    # The unit statuses never end up in the mapping file (they belong to this deal, not to your chart of accounts).
    csv_text = c.post("/api/mapping", data={"overrides": json.dumps({"Pet Rent": "other_income", "__units__": {"104": "vacant"}})}).text
    assert "pet rent,other_income" in csv_text and "104" not in csv_text
