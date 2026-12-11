"""The output workbook is a live model: totals are Excel formulas, and they land on the right numbers.

Expected numbers come from samples/expected.json (built from the sample data by scripts/make_samples.py),
never from running the parser. The LibreOffice tests open the file with no stored results, let LibreOffice
calculate every formula, and compare against what we wrote; they skip when LibreOffice isn't installed
(CI installs it)."""

from __future__ import annotations

import io
import json
import os
import shutil
import subprocess
import tempfile
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.header import find_property_name
from oyu.pipeline import process, to_workbook
from oyu.readers import Cell
from oyu.workbook import build

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
FIX = ROOT / "tests" / "fixtures"
EXPECTED = json.loads((SAMPLES / "expected.json").read_text())
AS_OF = date.fromisoformat(EXPECTED["as_of"])
SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")
if SOFFICE is None and os.environ.get("OYU_REQUIRE_LIBREOFFICE"):
    raise RuntimeError("OYU_REQUIRE_LIBREOFFICE is set but LibreOffice isn't installed, so the formula checks would be skipped.")
needs_lo = pytest.mark.skipif(SOFFICE is None, reason="LibreOffice not installed")


def _file(path: Path) -> tuple[bytes, str]:
    return path.read_bytes(), path.name


def larkspur():
    return process(rent_roll=_file(SAMPLES / "larkspur-flats-rent-roll.xlsx"), t12=_file(SAMPLES / "larkspur-flats-t12.xlsx"), as_of=AS_OF)


def _summary_rows(ws) -> dict[str, object]:
    return {r[1].value: r[2] for r in ws.iter_rows(min_row=12) if r[1].value}


def _os_row(ws, label: str):
    return next(r for r in ws.iter_rows(min_row=6) if r[0].value == label)


def recalculated(data: bytes):
    """Open the workbook in LibreOffice, calculate every formula, and read the results back."""
    with tempfile.TemporaryDirectory() as d:
        src = Path(d, "in.xlsx")
        src.write_bytes(data)
        subprocess.run([SOFFICE, f"-env:UserInstallation=file://{d}/profile", "--headless", "--calc", "--convert-to", "xlsx",
                        "--outdir", str(Path(d, "out")), str(src)], check=True, capture_output=True, timeout=180)
        return load_workbook(Path(d, "out", "in.xlsx"), data_only=True)


# ---------- header ----------

def test_header_shows_property_as_of_date_and_t12_period():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    ws = wb["Summary"]
    assert ws["B5"].value == "Larkspur Flats (sample data)"  # printed in A1 of both sample files
    assert ws["B6"].value.date() == AS_OF
    assert ws["B7"].value == "Dec 2025 to Nov 2026"
    for tab in ("Unit Mix", "Lease Expirations", "Operating Statement", "Reconciliation"):
        assert wb[tab]["A1"].value == "Larkspur Flats (sample data)", tab
        assert "Rent roll as of 2026-11-30" in wb[tab]["A3"].value and "Dec 2025 to Nov 2026" in wb[tab]["A3"].value


def test_property_name_is_only_read_never_guessed():
    g = lambda rows: [[Cell(v, f"S!{chr(65 + i)}{r + 1}") for i, v in enumerate(row)] for r, row in enumerate(rows)]  # noqa: E731
    assert find_property_name(g([["Birch Hollow Apartments"], ["Rent Roll"], ["Unit", "Rent"]]), 2) == ("Birch Hollow Apartments", "S!A1")
    assert find_property_name(g([["Twelve Month Cash Flow"], ["Properties: Birch Hollow"], ["Unit"]]), 2) == ("Birch Hollow", "S!A2")
    assert find_property_name(g([["Property:", "Elm Yard"], ["Unit"]]), 1) == ("Elm Yard", "S!B1")
    # Report titles and dates are not property names
    assert find_property_name(g([["Rent Roll"], ["As of: 11/30/2026"], ["Unit"]]), 2) is None
    assert find_property_name(g([["Income Statement - Trailing 12 Months"], ["Unit"]]), 1) is None


def test_no_property_name_leaves_a_blank_input_cell():
    report = process(rent_roll=_file(FIX / "edge" / "juniper-future-residents.csv"), as_of=AS_OF)  # the CSV has no title rows
    ws = load_workbook(io.BytesIO(to_workbook(report)), data_only=True)["Summary"]
    assert ws["B5"].value is None
    assert "Type the property name" in ws["D5"].value


def test_different_property_names_on_the_two_files_are_flagged():
    t12 = (SAMPLES / "larkspur-flats-t12.csv").read_text().replace("Larkspur Flats (sample data)", "Juniper Court", 1).encode()
    report = process(rent_roll=_file(SAMPLES / "larkspur-flats-rent-roll.xlsx"), t12=(t12, "t12.csv"), as_of=AS_OF)
    assert any(f.severity == "warning" and "Juniper Court" in f.message and "same property" in f.message for f in report.flags)
    assert not any("same property" in f.message for f in larkspur().flags)  # same name on both: no flag


# ---------- formulas ----------

def test_summary_numbers_are_formulas_with_the_right_values():
    data = to_workbook(larkspur())
    f = _summary_rows(load_workbook(io.BytesIO(data))["Summary"])
    v = _summary_rows(load_workbook(io.BytesIO(data), data_only=True)["Summary"])
    assert all(str(c.value).startswith("=") for c in f.values()), [k for k, c in f.items() if not str(c.value).startswith("=")]
    rr, t = EXPECTED["rent_roll"], EXPECTED["t12"]
    assert v["Total units"].value == rr["total_units"]
    assert v["Occupied units"].value == rr["occupied"]
    assert v["Vacant units"].value == rr["vacant"]
    assert v["Market rent, all units (monthly)"].value == pytest.approx(rr["market_rent_monthly"])
    assert v["In-place rent, occupied units (monthly)"].value == pytest.approx(rr["inplace_rent_occupied"])
    assert v["Loss-to-lease (monthly)"].value == pytest.approx(rr["loss_to_lease_monthly"])
    assert v["Total income (T-12)"].value == pytest.approx(t["total_income"])
    assert v["Total operating expenses (T-12)"].value == pytest.approx(t["total_expenses"])
    assert v["NOI (T-12)"].value == pytest.approx(t["noi"])
    assert v["NOI (T-3 annualized)"].value == pytest.approx(t["noi_t3"])
    assert v["Below-NOI items (T-12)"].value == pytest.approx(t["below_line"])
    assert "Operating Statement" in f["NOI (T-12)"].value and "COUNTIF" in f["Occupied units"].value


def test_operating_statement_categories_sum_the_mapped_lines():
    data = to_workbook(larkspur())
    ws = load_workbook(io.BytesIO(data), data_only=True)["Operating Statement"]
    wf = load_workbook(io.BytesIO(data))["Operating Statement"]
    from oyu.coa import CATEGORY_NAMES
    for key, want in EXPECTED["t12"]["categories"].items():
        row = _os_row(ws, CATEGORY_NAMES[key])
        assert row[14].value == pytest.approx(want), key  # column O = T-12
    assert _os_row(ws, "Net operating income")[14].value == pytest.approx(EXPECTED["t12"]["noi"])
    assert _os_row(ws, "Net operating income")[15].value == pytest.approx(EXPECTED["t12"]["noi_t3"])  # column P = T-3 annualized
    assert _os_row(wf, "Payroll")[2].value.startswith("=SUMIF('T-12 (mapped)'!$C$2:")
    assert _os_row(wf, "Net operating income")[14].value.startswith("=SUM(")
    results = [r[8].value for r in ws.iter_rows(min_row=6) if r[8].value in ("Ties", "DOES NOT TIE")]
    assert results == ["Ties", "Ties", "Ties"]  # income, expenses and NOI tie to the file's printed totals


def test_text_from_a_file_never_becomes_a_formula():
    months = ",".join(f"{m} 2026" for m in ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"))
    csv = f"Account,{months},Total\nIncome\nGross Potential Rent,{','.join(['1000'] * 12)},12000\n=HYPERLINK(\"http://x\") Fee,{','.join(['10'] * 12)},120\n"
    wb = load_workbook(io.BytesIO(to_workbook(process(t12=(csv.encode(), "t12.csv")))))
    cell = next(r[0] for r in wb["T-12 (mapped)"].iter_rows(min_row=2) if "HYPERLINK" in str(r[0].value))
    assert cell.data_type == "s"


def test_model_link_has_the_same_rows_on_every_deal():
    a = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    b = load_workbook(io.BytesIO(to_workbook(process(rent_roll=_file(FIX / "pms" / "yardi-rent-roll.xlsx")))), data_only=True)
    keys = lambda wb: [r[0].value for r in wb["Model Link"].iter_rows(min_row=2) if r[0].value]  # noqa: E731
    assert keys(a) == keys(b) and len(keys(a)) > 40
    # Rows never move: templates point at them. Append new keys at the end only.
    assert keys(a)[:6] == ["property_name", "rent_roll_as_of", "t12_first_month", "t12_last_month", "units", "occupied_units"]
    assert keys(a).index("t12_noi") == 42 and keys(a).index("t3a_noi") == 67
    # Rows added by the Dec 2026 expert panel audit come after t3a_noi, never in between.
    assert keys(a)[68:81] == ["t12_net_rental_income", "t3a_net_rental_income", "leased_pct", "exposure_pct", "notice_units", "preleased_units",
                              "month_to_month_leases", "holdover_leases", "market_rent_psf", "in_place_rent_psf", "recent_leases",
                              "recent_lease_avg_rent", "balances_owed"]
    # Then the short-statement rows (Dec 2026).
    assert keys(a)[81:86] == ["statement_months", "annualized_total_income", "annualized_total_opex", "annualized_noi", "annualized_net_rental_income"]
    # Then concessions and other charges on the rent roll (Dec 2026).
    assert keys(a)[86:93] == ["concession_units", "concessions_monthly", "effective_rent_monthly", "avg_effective_rent", "concessions_pct",
                            "other_charges_monthly", "other_charges_per_unit"]
    # Then the bedroom mix (Dec 2026).
    assert keys(a)[93:95] == ["total_bedrooms", "market_rent_per_bedroom"]
    assert keys(a)[95:110] == [f"{k}_{b}" for b in ("studio", "1bed", "2bed", "3bed", "4bed_plus") for k in ("units", "avg_market_rent", "avg_in_place_rent")]
    # Then rollover in dollars (Dec 2026).
    assert keys(a)[110:114] == ["leases_expiring_12m", "rent_expiring_12m", "rent_expiring_12m_pct", "rent_mtm_holdover_pct"]
    # Then trade-outs (Dec 2026).
    assert keys(a)[126:] == ["lease_date_issues"]  # then lease date checks
    assert keys(a)[114:126] == [k for g in ("new", "renewal", "recent") for k in (f"{g}_leases_90d", f"{g}_lease_avg_rent_90d", f"trade_out_{g}_dollars", f"trade_out_{g}_pct")]
    rows = {r[0].value: r[2].value for r in a["Model Link"].iter_rows(min_row=2)}
    assert rows["t12_noi"] == pytest.approx(EXPECTED["t12"]["noi"])
    assert rows["annualized_noi"] == pytest.approx(EXPECTED["t12"]["noi"]) and rows["statement_months"] == 12  # a full T-12: same number
    assert rows["units"] == EXPECTED["rent_roll"]["total_units"]
    assert "oyu_t12_noi" in a.defined_names
    assert {r[0].value: r[2].value for r in b["Model Link"].iter_rows(min_row=2)}["t12_noi"] is None  # no T-12 uploaded: blank, not 0


# ---------- recalculated in LibreOffice ----------

CASES = [
    ("larkspur", SAMPLES / "larkspur-flats-rent-roll.xlsx", SAMPLES / "larkspur-flats-t12.xlsx"),
    ("yardi", FIX / "pms" / "yardi-rent-roll.xlsx", FIX / "pms" / "yardi-t12.xlsx"),
    ("entrata", FIX / "pms" / "entrata-rent-roll.csv", FIX / "pms" / "entrata-t12.csv"),
    ("appfolio t12 only", None, FIX / "pms" / "appfolio-t12.xlsx"),
    ("juniper subtotals", FIX / "edge" / "juniper-subtotals.xlsx", None),
    ("juniper month-to-month", FIX / "edge" / "juniper-future-residents.csv", None),
    ("alder hap charges", FIX / "subsidy" / "alder-hap-charges.xlsx", None),
    ("alder subsidy column", FIX / "subsidy" / "alder-subsidy-column.xlsx", None),
]


@needs_lo
@pytest.mark.parametrize("name,rr,t12", CASES, ids=[c[0] for c in CASES])
def test_every_formula_recalculates_to_the_same_number(name, rr, t12):
    report = process(rent_roll=_file(rr) if rr else None, t12=_file(t12) if t12 else None, as_of=AS_OF)
    book = build(report)
    wb = recalculated(book.save(with_cache=False))
    wrong = []
    for title, cache in book.cache.items():
        for ref, want in cache.items():
            got = wb[title][ref].value
            if hasattr(got, "date") and isinstance(want, date):
                got = got.date()
            if want in ("", None) and got in ("", None):
                continue
            if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(want - got) <= 1e-6 * max(1.0, abs(want)):
                continue
            if want != got:
                wrong.append((title, ref, want, got))
    assert sum(len(c) for c in book.cache.values()) > 90
    assert not wrong, wrong[:10]


@needs_lo
def test_recategorizing_a_line_moves_noi():
    """The model is live: move one T-12 line to Below NOI on the mapped tab and NOI goes up by that line."""
    report = larkspur()
    wb = load_workbook(io.BytesIO(to_workbook(report)))
    ws = wb["T-12 (mapped)"]
    row = next(r for r in ws.iter_rows(min_row=2) if r[2].value == "Repairs & maintenance")
    line_total = next(it.total for it in report.t12.items if it.row_ref == row[18].value)
    row[2].value = "Below NOI (capex, reserves, debt, non-operating)"
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    noi = _summary_rows(out["Summary"])["NOI (T-12)"].value
    assert noi == pytest.approx(EXPECTED["t12"]["noi"] + line_total)


@needs_lo
def test_changing_the_as_of_date_rebuckets_lease_expirations():
    """Type a new as-of date on the Summary and the expiration schedule follows it, the same way the parser would."""
    later = date(2026, 12, 31)
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())))
    wb["Summary"]["B6"].value = later
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())["Lease Expirations"]
    rows = []
    for r in out.iter_rows(min_row=6):
        if r[0].value == "Total (equals occupied units)":
            break
        rows.append(r)
    want = process(rent_roll=_file(SAMPLES / "larkspur-flats-rent-roll.xlsx"), as_of=later).rent_roll.expirations
    assert [r[1].value for r in rows] == [e["Leases"] for e in want]
    assert [r[4].value for r in rows] == pytest.approx([e["Rent"] for e in want])  # rent rolling each month follows too
    assert out["A7"].value.date() == date(2026, 12, 1)
