"""Fixes from running the whole Wrenfield Commons package end to end, the way an analyst would (Dec 16).

Expected values come from samples/wrenfield-commons/expected.json and ANSWER_KEY.md (the generator's own data):
  - the Feb 2026 real estate tax true-up credit (-12,400) is flagged;
  - 5 of the 10 leases past their end date pay a month-to-month fee, so they're month-to-month, not holdover;
  - the OM's Year 1 taxes (+2% on the T-12, no reassessment) and insurance (below actual) are flagged, and the
    T-12 Adjusted NOI gap is split into income (+18,744 bad debt normalized) and expenses (-51,200 storm repairs);
  - on a scan, one smudged Bldg cell no longer renames every unit (which broke the A/R match);
  - the A/R aging's "4303" matches a rent roll that names it "4-4303", only when no other building has a 4303;
  - a misread "Page 1 of 3" footer on a scan ("Page iol3") is page furniture, not a T-12 line.
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

from oyu.ar import compare_rent_roll, read_ar
from oyu.pdf import _OCR_PAGE_RE, PdfGrid
from oyu.pipeline import process
from oyu.readers import Cell, read_path
from oyu.rentroll import parse_rent_roll
from oyu.t12 import parse_t12
from oyu.thresholds import Thresholds, using

D = Path(__file__).resolve().parent.parent / "samples" / "wrenfield-commons"
E = json.loads((D / "expected.json").read_text())
RR, T, OM, AR = E["rent_roll"], E["t12"], E["om"], E["ar_aging"]


def b(name: str) -> tuple[bytes, str]:
    p = D / f"wrenfield-commons-{name}"
    return p.read_bytes(), p.name


@pytest.mark.parametrize("ext", ["xlsx", "pdf"])
def test_tax_true_up_month_is_flagged(ext):
    t = parse_t12(read_path(D / f"wrenfield-commons-t12.{ext}"))
    credit = T["one_time_items"]["Real estate tax true-up (Feb 2026)"]
    msgs = [x.message for x in t.result.flags if "true-up" in x.message]
    assert len(msgs) == 1, msgs
    assert msgs[0].startswith("'Real Estate Taxes' is ") and " in 11 of 12 months, but Feb 2026 is " in msgs[0]
    assert f"({credit:+,.0f})" in msgs[0]


def test_odd_month_check_can_be_turned_off_and_stays_quiet_elsewhere():
    with using(Thresholds({"t12_odd_month_share": None})):
        t = parse_t12(read_path(D / "wrenfield-commons-t12.xlsx"))
    assert not [x for x in t.result.flags if "true-up" in x.message]
    samples = Path(__file__).resolve().parent.parent / "samples"
    for p in sorted(samples.glob("*t12*")):
        if p.suffix in (".xlsx", ".csv"):
            assert not [x for x in parse_t12(read_path(p)).result.flags if "true-up" in x.message], p.name


@pytest.mark.parametrize("ext", ["xlsx", "pdf"])
def test_leases_billed_a_month_to_month_fee_are_month_to_month(ext):
    r = parse_rent_roll(read_path(D / f"wrenfield-commons-rent-roll.{ext}")).result
    mtm = RR["month_to_month_fee_units"]
    assert r.metric("Month-to-month leases") == mtm
    assert r.metric("Leases past their end date (holdover)") == RR["leases_past_end"] - mtm
    assert any(f"{mtm} lease(s) past their end date are billed a month-to-month fee (mtmfee)" in x.message for x in r.flags)


def test_broker_projection_flags_match_the_answer_key():
    rep = process(rent_roll=b("rent-roll.xlsx"), t12=b("t12.xlsx"), om=b("om.pdf"))
    msgs = [x.message for x in rep.flags if x.source == "om"]
    pf, own, ba = OM["year1_pro_forma"], T["owner_sections"], OM["broker_vs_actual"]
    tax = next(m for m in msgs if "Year 1 Pro Forma taxes" in m)
    assert f"({pf['taxes']:,.0f}) are {(pf['taxes'] - own['taxes']) / own['taxes']:+.1%} over your T-12 ({own['taxes']:,.0f})" in tax
    assert f"prices a sale ({OM['facts']['price']:,.0f})" in tax
    ins = next(m for m in msgs if "Year 1 Pro Forma insurance" in m)
    assert f"({pf['insurance']:,.0f}) is below your T-12 ({own['insurance']:,.0f}; {pf['insurance'] - own['insurance']:+,.0f}" in ins
    inc = next(m for m in msgs if "T-12 Adjusted total income" in m)
    assert f"({ba['bad_debt_normalization']:+,.0f})" in inc
    exp = next(m for m in msgs if "T-12 Adjusted total operating expenses" in m)
    assert f"({-ba['storm_repairs_removed']:+,.0f})" in exp
    assert not [x for x in rep.flags if x.source == "om" and x.severity == "error"]


def test_reassessment_warning_can_be_turned_off():
    rep = process(rent_roll=b("rent-roll.xlsx"), t12=b("t12.xlsx"), om=b("om.pdf"), thresholds=Thresholds({"om_tax_reassess_share": None}))
    assert not [x for x in rep.flags if "resets the assessed value" in x.message]


def _rr_grid(rows: list[list], scanned: bool) -> PdfGrid:
    head = ["Unit", "Bldg", "Unit Type", "SqFt", "Status", "Market Rent", "Rent"]
    g = PdfGrid([[Cell(v, f"t.pdf p1!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate([head, *rows])])
    g.scanned = scanned
    return g


ONE_SMUDGE = [["101", "1", "A1", 700.0, "Occupied", 1000.0, 1000.0], ["102", "1", "A1", 700.0, "Occupied", 1000.0, 1000.0],
              ["103", "1", "A1", 700.0, "Vacant", 1000.0, None], ["103", "o1", "A1", 700.0, "Occupied", 1000.0, 1000.0]]


def test_one_smudged_building_on_a_scan_does_not_rename_every_unit():
    rr = parse_rent_roll(_rr_grid(ONE_SMUDGE, scanned=True))
    assert [u.unit for u in rr.units] == ["101", "102", "103"]
    assert any("Unit 103 appears more than once" in x.message and x.severity == "error" for x in rr.result.flags)


def test_one_repeat_in_a_typed_file_is_still_per_building():
    rr = parse_rent_roll(_rr_grid(ONE_SMUDGE, scanned=False))
    assert [u.unit for u in rr.units] == ["1-101", "1-102", "1-103", "o1-103"]


def test_real_per_building_numbering_on_a_scan_still_names_building_unit():
    rows = [[u, bl, "A1", 700.0, "Occupied", 1000.0, 1000.0] for bl in ("1", "2") for u in ("101", "102")]
    assert [u.unit for u in parse_rent_roll(_rr_grid(rows, scanned=True)).units] == ["1-101", "1-102", "2-101", "2-102"]


def test_ar_matches_bare_unit_numbers_to_building_unit_names():
    ag = read_ar(*b("ar-aging.xlsx"))
    real = parse_rent_roll(read_path(D / "wrenfield-commons-rent-roll.xlsx"))
    units = [SimpleNamespace(unit=f"{u.unit[0]}-{u.unit}", balance=u.balance, balance_ref=u.balance_ref) for u in real.units]
    flags = compare_rent_roll(ag, SimpleNamespace(units=units, as_of=None))
    assert not [x for x in flags if x.severity != "info"], flags[:3]
    assert any(f"All {AR['residents_current_with_balance']} current residents' A/R balances match" in x.message for x in flags)


def test_ar_never_guesses_between_two_buildings():
    ag = read_ar(*b("ar-aging.xlsx"))
    first = ag.current[0]
    units = [SimpleNamespace(unit=f"{bl}-{first.unit}", balance=first.net, balance_ref="x") for bl in ("A", "B")]
    flags = compare_rent_roll(ag, SimpleNamespace(units=units, as_of=None))
    assert any(f"Unit {first.unit} is on the A/R aging as a current resident but not on the rent roll" in x.message for x in flags)


@pytest.mark.parametrize("text, page", [("Page iol3", True), ("Page 1 of 3", True), ("Page l of 3", True), ("page 2 o1 3", True),
                                        ("Page rent 1", False), ("Pagewise 3", False), ("1,250.00", False)])
def test_misread_page_footer_pattern(text, page):
    assert bool(_OCR_PAGE_RE.match(text)) is page


def test_cli_prints_rent_per_sq_ft_in_cents_and_the_ar_summary(tmp_path):
    out = subprocess.run([sys.executable, "-m", "oyu.cli", "--rent-roll", str(D / "wrenfield-commons-rent-roll.xlsx"),
                          "--ar", str(D / "wrenfield-commons-ar-aging.xlsx"), "--out", str(tmp_path / "o.xlsx")],
                         capture_output=True, text=True, check=True).stdout
    psf = RR["market_rent_monthly"] / RR["total_sqft"]
    assert f"{psf:,.2f}" in next(line for line in out.splitlines() if "Average market rent per sq ft" in line)
    net = next(line for line in out.splitlines() if line.startswith("A/R aging") and "A/R net" in line)
    assert f"{AR['grand_total_net']:,.0f}" in net


def test_self_host_page_takes_scans_and_hosted_page_is_unchanged():
    from oyu.web import render_page

    mine, hosted = render_page(), render_page(topbar="x", scrub=False, scans=False)
    assert "Rent roll <small>.xlsx, .csv or PDF (text or scanned" in mine
    assert "Rent roll <small>.xlsx, .csv or text PDF</small>" in hosted
    assert "scanned" not in hosted


def _charge_grid(units: list[tuple[str, str]], scanned: bool) -> PdfGrid:
    """A rent roll with one row per charge: (unit, first charge code). Each unit: market 1000, that code 1000, rubs 60."""
    rows: list[list] = [["Unit", "Unit Status", "Market Rent", "Charge Code", "Amount"]]
    for unit, code in units:
        rows += [[unit, "Occupied", 1000.0, code, 1000.0], [None, None, None, "rubs", 60.0]]
    g = PdfGrid([[Cell(v, f"s.pdf p1!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate(rows)])
    g.scanned = scanned
    return g


def test_scan_reads_rem_as_rent_and_says_so():
    units = [(str(101 + i), "rem" if i == 3 else "rent") for i in range(25)]
    rr = parse_rent_roll(_charge_grid(units, scanned=True))
    assert all(u.rent == 1000 for u in rr.units)
    assert any("Unit 104 ('rem')" in x.message and x.severity == "warning" for x in rr.result.flags)
    typed = parse_rent_roll(_charge_grid(units, scanned=False))  # a typed file is never respelled
    assert next(u for u in typed.units if u.unit == "104").rent is None
    assert any("Unit 104: occupied but no rent charge found" in x.message and x.severity == "warning" for x in typed.result.flags)


def test_scan_with_an_unreadable_rent_code_is_an_error():
    units = [(str(101 + i), "parking" if i == 3 else "rent") for i in range(25)]
    rr = parse_rent_roll(_charge_grid(units, scanned=True))
    assert next(u for u in rr.units if u.unit == "104").rent is None
    assert any("Unit 104: occupied but no rent charge found" in x.message and x.severity == "error" for x in rr.result.flags)


def test_scan_unit_number_out_of_order_names_both_units():
    units = [(str(101 + i), "rent") for i in range(25)]
    units[10] = ("188", "rent")  # 111 misread as 188 (two digits off, so not renumbered): 112 now comes after a bigger number
    rr = parse_rent_roll(_charge_grid(units, scanned=True))
    bad = [x.message for x in rr.result.flags if "out of the report's order" in x.message]
    assert bad == [next(m for m in bad if m.startswith("Unit 188 comes before Unit 112"))]
    assert not [x for x in parse_rent_roll(_charge_grid(units, scanned=False)).result.flags if "out of the report's order" in x.message]
