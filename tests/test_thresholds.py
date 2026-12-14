"""Warning thresholds: every one is either a cited lender rule or a labeled, adjustable default.

Expected numbers come from samples/expected.json (Larkspur Flats) or are worked out by hand below,
never from running the parser:

  Larkspur T-12: GPR 1,030,624; vacancy -62,608; bad debt -4,816
    bad debt / GPR = 4,816 / 1,030,624 = 0.467%
    (vacancy + bad debt) / GPR = 67,424 / 1,030,624 = 6.54%  -> above Freddie Mac's 5% floor, so no note by default
  Larkspur rent roll: 43 occupied of 48 = 89.6%             -> above Fannie Mae's 85%, so no note by default
  Larkspur GPR, last month vs rent roll market rent: +5.0% (gpr_last_month_diff), right on the default 5% line

  Small rent roll made up below:
    301  market 1,000  rent 1,900  occupied  (1.9x market: under the 2x default, over a 1.5x line)
    302  market 1,000  rent 1,000  occupied
    303  market 1,000  rent   550  occupied  (0.55x market: over the 0.5x default, under a 0.6x line)
    304  market 1,000              vacant
  Physical occupancy 3 / 4 = 75%: under Fannie Mae's 85%, so an info note by default.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.cli import main
from oyu.pipeline import process, to_workbook
from oyu.thresholds import (
    DEFAULTS,
    THRESHOLDS,
    Thresholds,
    current,
    export_thresholds,
    load_thresholds,
    using,
)

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "samples"
EXP = json.loads((SAMPLES / "expected.json").read_text())


def _larkspur(th: Thresholds | None = None):
    rr = SAMPLES / "larkspur-flats-rent-roll.xlsx"
    t = SAMPLES / "larkspur-flats-t12.xlsx"
    return process((rr.read_bytes(), rr.name), (t.read_bytes(), t.name), thresholds=th)


SMALL = "Unit,Market Rent,Lease Rent,Status\n301,1000,1900,Occupied\n302,1000,1000,Occupied\n303,1000,550,Occupied\n304,1000,,Vacant\n"


def _small(th: Thresholds | None = None):
    return process((SMALL.encode(), "rr.csv"), thresholds=th)


def _msgs(report, words: str) -> list[str]:
    return [f.message for f in report.flags if words in f.message]


# ---------- the table itself ----------

def test_every_threshold_is_sourced_or_labeled_default():
    keys = [t.key for t in THRESHOLDS]
    assert len(keys) == len(set(keys))
    for t in THRESHOLDS:
        assert t.basis in ("source", "default"), t.key
        assert t.what and t.why, t.key
        if t.basis == "source":
            assert "https://" in t.why and ("Freddie Mac" in t.why or "Fannie Mae" in t.why), t.key
    # The two lender rules we cite, with the numbers the guides print.
    assert DEFAULTS["agency_min_vacancy_collection_loss"] == 0.05
    assert DEFAULTS["agency_min_physical_occupancy"] == 0.85
    # No published "too much bad debt" line exists, so that check is off until you set one.
    assert DEFAULTS["t12_bad_debt_warn_share"] is None


def test_csv_round_trip_and_bad_input():
    assert load_thresholds(export_thresholds()).rows() == DEFAULTS.rows()
    th = load_thresholds("key,value\nrecon_gpr_tolerance,3%\nt12_bad_debt_warn_share,0.02\nagency_min_physical_occupancy,off\n")
    assert th["recon_gpr_tolerance"] == pytest.approx(0.03)
    assert th["t12_bad_debt_warn_share"] == 0.02
    assert th["agency_min_physical_occupancy"] is None
    assert th.changed("recon_gpr_tolerance") and not th.changed("recon_close_share")
    with pytest.raises(ValueError, match="Unknown threshold"):
        load_thresholds("key,value\nnot_a_threshold,1\n")
    with pytest.raises(ValueError, match="can't be turned off"):
        load_thresholds("key,value\nrecon_gpr_tolerance,\n")
    with pytest.raises(ValueError, match="isn't a number"):
        load_thresholds("key,value\nrecon_gpr_tolerance,five\n")
    with pytest.raises(ValueError, match="key,value"):
        load_thresholds("name,amount\nx,1\n")


def test_using_restores_defaults():
    with using(Thresholds({"recon_gpr_tolerance": 0.01})):
        assert current()["recon_gpr_tolerance"] == 0.01
    assert current() is DEFAULTS


# ---------- defaults leave the sample as it was ----------

def test_defaults_add_no_new_flags_on_larkspur():
    r = _larkspur()
    assert not _msgs(r, "Bad debt (")
    assert not _msgs(r, "Freddie Mac")
    assert not _msgs(r, "Fannie Mae")
    assert not _msgs(r, "thresholds file")


# ---------- bad debt (off by default) ----------

def test_bad_debt_line_when_set():
    share = -EXP["t12"]["categories"]["bad_debt"] / EXP["t12"]["categories"]["gpr"]  # 0.467%
    assert share == pytest.approx(0.004673, abs=1e-6)
    r = _larkspur(Thresholds({"t12_bad_debt_warn_share": 0.004}))
    hit = [f for f in r.flags if f.message.startswith("Bad debt (T-12)")]
    assert len(hit) == 1 and hit[0].severity == "warning" and f"{share:.1%}" in hit[0].message
    assert _msgs(r, "changed 1 warning threshold")
    assert not _msgs(_larkspur(Thresholds({"t12_bad_debt_warn_share": 0.05})), "Bad debt (")


# ---------- Freddie Mac 5% vacancy and collection loss floor ----------

def test_vacancy_collection_loss_floor():
    c = EXP["t12"]["categories"]
    share = -(c["vacancy"] + c["bad_debt"]) / c["gpr"]  # 6.54%: above 5%, so nothing by default
    r = _larkspur(Thresholds({"agency_min_vacancy_collection_loss": 0.07}))
    hit = _msgs(r, "Freddie Mac Guide 17.2(k)")
    assert len(hit) == 1 and f"{share:.1%}" in hit[0]
    assert [f.severity for f in r.flags if "17.2(k)" in f.message] == ["info"]


# ---------- Fannie Mae 85% physical occupancy ----------

def test_physical_occupancy_floor():
    rr = EXP["rent_roll"]
    occ = rr["occupied"] / rr["total_units"]  # 89.6%
    r = _larkspur(Thresholds({"agency_min_physical_occupancy": 0.9}))
    hit = _msgs(r, "Fannie Mae requires")
    assert len(hit) == 1 and f"{occ:.1%}" in hit[0]
    small = _small()
    assert len(_msgs(small, "Physical occupancy is 75.0%, under the 85% Fannie Mae requires")) == 1
    assert not _msgs(_small(Thresholds({"agency_min_physical_occupancy": None})), "Fannie Mae")


# ---------- reconciliation tolerance ----------

def test_tighter_gpr_tolerance_turns_close_into_check():
    assert EXP["reconciliation"]["gpr_last_month_diff"] == 0.05
    by_default = [c for c in _larkspur().checks if c.name.startswith("Gross potential rent: ") and "monthly" in c.name]
    assert [c.result for c in by_default] == ["close"]
    r = _larkspur(Thresholds({"recon_gpr_tolerance": 0.04}))
    tight = [c for c in r.checks if c.name.startswith("Gross potential rent: ") and "monthly" in c.name]
    assert [(c.result, c.tolerance) for c in tight] == [("check", "within 4%")]
    assert [f.severity for f in r.flags if f.message.startswith("GPR in ")] == ["warning"]
    assert not [f for f in _larkspur().flags if f.message.startswith("GPR in ")]
    loose = [c for c in _larkspur(Thresholds({"recon_gpr_tolerance": 0.2})).checks if c.name.startswith("Gross potential rent: ")]
    assert [c.result for c in loose] == ["ok", "ok"]
    # The workbook writes the tolerance in use, and lists every threshold on the Sources tab.
    wb = load_workbook(io.BytesIO(to_workbook(r)))
    rec = wb["Reconciliation"]
    row = next(i for i in range(6, rec.max_row + 1) if str(rec.cell(i, 1).value).startswith("Gross potential rent:") and "monthly" in str(rec.cell(i, 1).value))
    assert rec.cell(row, 5).value == 0.04
    src = [(c[0].value, c[1].value) for c in wb["Sources"].iter_rows()]
    assert ("default (yours)", "recon_gpr_tolerance = 4%") in src
    assert ("source", "agency_min_physical_occupancy = 85%") in src
    assert ("default", "t12_bad_debt_warn_share = off") in src


# ---------- rent roll typo checks ----------

def test_rent_vs_market_multiples():
    far = lambda r: sorted(m.split(":")[0] for m in _msgs(r, "is far from market"))
    assert far(_small()) == []  # 1.9x and 0.55x are inside 0.5x to 2x
    assert far(_small(Thresholds({"rr_rent_high_multiple": 1.5, "rr_rent_low_multiple": 0.6}))) == ["Unit 301", "Unit 303"]


# ---------- CLI ----------

def test_cli_export_and_use(tmp_path):
    out = tmp_path / "th.csv"
    assert main(["--export-thresholds", str(out)]) == 0
    text = out.read_text()
    assert text.splitlines()[0] == "key,value,unit,basis,what it does,source or why"
    assert len(text.splitlines()) == 1 + len(THRESHOLDS)
    bad = tmp_path / "bad.csv"
    bad.write_text("key,value\nnope,1\n")
    assert main(["--rent-roll", str(SAMPLES / "larkspur-flats-rent-roll.xlsx"), "--thresholds", str(bad), "--out", str(tmp_path / "x.xlsx")]) == 2


# ---------- web app ----------

def test_web_thresholds_download_and_upload():
    from fastapi.testclient import TestClient

    from oyu import web

    c = TestClient(web.app)
    got = c.get("/api/thresholds")
    assert got.status_code == 200 and got.text == export_thresholds()
    assert 'name="thresholds"' in c.get("/").text
    rr = (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()
    t = (SAMPLES / "larkspur-flats-t12.xlsx").read_bytes()
    files = [("rent_roll", ("rr.xlsx", rr)), ("t12", ("t12.xlsx", t))]
    base = c.post("/api/review", files=files).json()
    tight = c.post("/api/review", files=[*files, ("thresholds", ("th.csv", b"key,value\nrecon_gpr_tolerance,4%\n"))]).json()
    count = lambda d: next(s["text"] for s in d["summary"] if s["name"] == "Flags")
    w0, w1 = (int(count(d).split(", ")[1].split()[0]) for d in (base, tight))
    assert w1 == w0 + 1  # the GPR check now warns
    bad = c.post("/api/review", files=[*files, ("thresholds", ("th.csv", b"key,value\nnope,1\n"))])
    assert bad.status_code == 422 and "Unknown threshold" in bad.text
