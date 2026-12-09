"""Subsidized / affordable units are flagged and kept apart from market-rate rents.

The Alder Commons files come from scripts/make_subsidy_samples.py; expected.json is computed from that
script's data, never from the parser."""

import io
import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.readers import Cell, _normalize, read_path_sheets
from oyu.rentroll import _read_subsidy_cell, _subsidy_word, parse_rent_roll, pick_sheet

FIX = Path(__file__).parent / "fixtures" / "subsidy"
E = json.loads((FIX / "expected.json").read_text(encoding="utf-8"))
AS_OF = date(2026, 11, 30)
SAMPLES = Path(__file__).resolve().parent.parent / "samples"


def _grid(rows):
    return [[Cell(_normalize(v), f"Test!{chr(65 + c)}{r + 1}") for c, v in enumerate(row)] for r, row in enumerate(rows)]


def _parse(name):
    return parse_rent_roll(pick_sheet(read_path_sheets(FIX / name)), as_of=AS_OF)


@pytest.mark.parametrize("name", ["alder-subsidy-column.xlsx", "alder-status-words.csv"])
def test_subsidized_units_found_and_split_from_market_rate(name):
    rr = _parse(name)
    r = rr.result
    assert [u.unit for u in rr.units if u.subsidized] == E["subsidized_units"]
    assert r.metric("Subsidized / affordable units") == len(E["subsidized_units"])
    assert r.metric("Market rent, subsidized units (monthly)") == pytest.approx(E["subsidized_market_rent"], abs=0.01)
    assert r.metric("In-place rent, subsidized units (monthly)") == pytest.approx(E["subsidized_inplace_rent"], abs=0.01)
    assert r.metric("In-place rent, market-rate units (monthly)") == pytest.approx(E["market_rate_inplace_rent"], abs=0.01)
    assert r.metric("Loss-to-lease, market-rate units only (monthly)") == pytest.approx(E["market_rate_loss_to_lease"], abs=0.01)
    assert r.metric("Loss-to-lease %, market-rate units only") == pytest.approx(E["market_rate_loss_to_lease_pct"])
    # The all-units numbers don't move: subsidized units are split out, never dropped.
    assert r.metric("Total units") == E["total_units"]
    assert r.metric("Occupied units") == E["occupied"]
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(E["inplace_rent_occupied"], abs=0.01)
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(E["loss_to_lease_monthly"], abs=0.01)
    warn = [f for f in r.flags if f.severity == "warning"]
    assert len(warn) == 1 and warn[0].message.startswith(f"{len(E['subsidized_units'])} subsidized or affordable unit(s)")
    assert sum(row["Subsidized units"] for row in rr.unit_mix) == len(E["subsidized_units"])


def test_hap_charges_count_as_rent_and_mark_the_unit():
    rr = _parse("alder-hap-charges.xlsx")
    r = rr.result
    assert [u.unit for u in rr.units if u.subsidized] == E["hap_units"]
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(E["inplace_rent_occupied"], abs=0.01)
    assert r.metric("In-place rent, subsidized units (monthly)") == pytest.approx(E["hap_file_subsidized_inplace_rent"], abs=0.01)
    assert r.metric("In-place rent, market-rate units (monthly)") == pytest.approx(E["hap_file_market_rate_inplace_rent"], abs=0.01)
    by_unit = {u.unit: u for u in rr.units}
    for unit, amount in E["hap_amounts"].items():
        assert any(c == "hap" and a == pytest.approx(amount) for c, a, _ in by_unit[unit].charges)
        assert by_unit[unit].other_charges == 0  # HAP is rent, not an other charge
    assert by_unit["101"].other_charges == pytest.approx(35.0)
    msgs = [f.message for f in r.flags]
    assert any(m.startswith("Housing-program charges (HAP / subsidy codes) counted as rent") for m in msgs)
    assert not any("other charges, not rent" in m and "hap" in m for m in msgs)


def test_unknown_subsidy_label_is_flagged_not_guessed():
    rr = parse_rent_roll(_grid([
        ["Unit", "Status", "Program", "Market Rent", "Rent"],
        ["1", "Occupied", "Section 8", 1000, 1000],
        ["2", "Occupied", "Market", 1000, 950],
        ["3", "Occupied", "Pending recert", 1000, 900],
        ["4", "Occupied", None, 1000, 975],
    ]))
    assert [u.unit for u in rr.units if u.subsidized] == ["1"]
    assert any(f.severity == "warning" and f.ref == "Test!C4" and "Pending recert" in f.message for f in rr.result.flags)
    assert rr.result.metric("In-place rent, market-rate units (monthly)") == 950 + 900 + 975


def test_numeric_subsidy_column_reads_positive_amounts_as_subsidized():
    rr = parse_rent_roll(_grid([
        ["Unit", "Status", "HAP Amount", "Market Rent", "Rent"],
        ["1", "Occupied", 640, 1200, 1200],
        ["2", "Occupied", 0, 1200, 1150],
    ]))
    assert [u.unit for u in rr.units if u.subsidized] == ["1"]
    assert rr.units[0].subsidy_ref == "Test!C2"


def test_subsidized_rent_far_below_market_points_at_the_subsidy():
    rr = parse_rent_roll(_grid([
        ["Unit", "Status", "Subsidy", "Market Rent", "Rent"],
        ["1", "Occupied", "Section 8", 1400, 310],
        ["2", "Occupied", None, 1400, 1380],
    ]))
    msgs = [f.message for f in rr.result.flags if f.ref == "Test!E2"]
    assert len(msgs) == 1 and "resident's share" in msgs[0] and "typo" not in msgs[0]


@pytest.mark.parametrize("text, expected", [
    ("Section 8", "section 8"), ("Sec 8", "sec 8"), ("LIHTC 60% AMI", "lihtc"), ("Occupied-HAP", "hap"),
    ("HCV Voucher", "hcv"), ("Hapgood", None), ("Occupied", None), ("Tammie Smith", None), ("Market", None),
])
def test_subsidy_words_match_whole_words_only(text, expected):
    assert _subsidy_word(text) == expected


@pytest.mark.parametrize("value, kind", [("Market", "market"), ("Conventional", "market"), (None, "blank"), ("60%", "subsidized"),
                                         ("0", "market"), (0.6, "subsidized"), ("Pending recert", "unknown")])
def test_subsidy_cell_reading(value, kind):
    assert _read_subsidy_cell(Cell(_normalize(value), "A1")) == kind


def test_existing_samples_have_no_subsidy_noise():
    for path in [SAMPLES / "larkspur-flats-rent-roll.xlsx", *sorted((FIX.parent / "pms").glob("*rent-roll*")), *sorted((FIX.parent / "edge").glob("juniper*"))]:
        rr = parse_rent_roll(pick_sheet(read_path_sheets(path)), as_of=AS_OF)
        assert not any(u.subsidized for u in rr.units), path.name
        with pytest.raises(KeyError):
            rr.result.metric("Subsidized / affordable units")


def test_workbook_and_review_show_subsidies():
    data = (FIX / "alder-subsidy-column.xlsx").read_bytes()
    report = process(rent_roll=(data, "alder-subsidy-column.xlsx"), as_of=AS_OF)
    wb = load_workbook(io.BytesIO(to_workbook(report)))
    ws = wb["Rent Roll (clean)"]
    header = [c.value for c in ws[1]]
    col = header.index("Subsidy / program (as in file)")
    marked = [row[0].value for row in ws.iter_rows(min_row=2) if row[col].value]
    assert marked == E["subsidized_units"]
    assert "Subsidized units" in [c.value for c in wb["Unit Mix"][5]]  # header row under the title block
    sources = {r[1].value for r in wb["Sources"].iter_rows(min_row=2)}
    assert "Loss-to-lease, market-rate units only (monthly)" in sources

    from oyu.web import review_payload
    d = review_payload(report)
    names = {s["name"]: s["value"] for s in d["summary"]}
    assert names["Subsidized / affordable units"] == len(E["subsidized_units"])
    assert names["In-place rent, subsidized units (monthly)"] == pytest.approx(E["subsidized_inplace_rent"])
    assert any("subsidized or affordable" in f["message"] for f in d["flags"])
