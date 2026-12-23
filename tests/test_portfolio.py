"""Portfolio deals: several properties, split out of multi-property files, paired by name, rolled up (oyu/split.py,
oyu/portfolio.py, oyu/portfolio_book.py, oyu/portfolio_cli.py).

Expected numbers come from samples/calder-valley-portfolio/expected.json, written by scripts/make_portfolio_samples.py
from its own data, never from running the parser. Hand-worked allocation and pro forma numbers are worked out here
from those expected figures."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from oyu.portfolio import process_portfolio, same_property, split_file
from oyu.portfolio_book import build_portfolio, to_portfolio_workbook

try:
    from test_pro_forma import irr
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_pro_forma import irr
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).resolve().parent.parent
PKG = ROOT / "samples" / "calder-valley-portfolio"
FIX = ROOT / "tests" / "fixtures" / "portfolio"
EXP = json.loads((PKG / "expected.json").read_text())
NAMES = list(EXP["properties"])
COMBINED, TESSALY, OWNER = "calder-valley-rent-roll-quillon-brannock.xlsx", "calder-valley-rent-roll-tessaly.csv", "calder-valley-t12-owner-package.xlsx"


def f(path: Path) -> tuple[bytes, str]:
    return path.read_bytes(), path.name


def package(**kw):
    return process_portfolio(rent_rolls=[f(PKG / COMBINED), f(PKG / TESSALY)], t12s=[f(PKG / OWNER)], **kw)


def metric(p, name):
    return next(m.value for _, m in p.report.metrics if m.name == name)


@pytest.fixture(scope="module")
def pf():
    return package(name="Calder Valley Portfolio")


# ---------- splitting


def test_combined_rent_roll_splits_by_property_headings():
    s = split_file(*f(PKG / COMBINED), "rent_roll")
    assert s.shape == "headings"
    assert [p.name for p in s.parts] == ["qlnrdg - Quillon Ridge", "brnkct - Brannock Court"]
    assert [p.name_ref for p in s.parts] == ["Rent Roll!A6", "Rent Roll!A129"]
    assert len(s.grand_rows) == 1 and s.grand_rows[0][0].text == "Grand Total"


def test_property_column_and_one_sheet_per_property_and_stacked_headings():
    col = split_file(*f(FIX / "rent-roll-property-column.csv"), "rent_roll")
    assert col.shape == "column" and [p.name for p in col.parts] == NAMES
    sheets = split_file(*f(PKG / OWNER), "t12")
    assert sheets.shape == "sheets" and [p.name for p in sheets.parts] == NAMES
    assert sheets.roll_up_name == "Consolidated"  # the seller's roll-up is kept for the tie-out, not a property
    stacked = split_file(*f(FIX / "t12-stacked.xlsx"), "t12")
    assert stacked.shape == "headings" and [p.name for p in stacked.parts] == NAMES


def test_a_one_property_file_is_not_split():
    s = split_file(*f(PKG / TESSALY), "rent_roll")
    assert s.shape == "one property" and len(s.parts) == 1
    assert s.parts[0].name == "Tessaly Gardens"  # named from its Property column


def test_every_cell_keeps_its_place_in_the_file():
    """Cut rows still point at the original sheet and cell, so every number traces to the file."""
    s = split_file(*f(PKG / COMBINED), "rent_roll")
    refs = [c.ref for row in s.parts[1].grid for c in row if not c.is_empty]
    assert all(r.startswith("Rent Roll!") for r in refs)
    assert "Rent Roll!A130" in refs and "Rent Roll!A7" not in refs  # Brannock's first unit row; none of Quillon's units


# ---------- each property reads like a one-property file


@pytest.mark.parametrize("files", [
    ([PKG / COMBINED, PKG / TESSALY], [PKG / OWNER]),
    ([FIX / "rent-roll-property-column.csv"], [FIX / "t12-stacked.xlsx"]),
], ids=["package", "other shapes"])
def test_each_property_matches_the_answer_key(files):
    rrs, ts = files
    pf = process_portfolio(rent_rolls=[f(p) for p in rrs], t12s=[f(p) for p in ts])
    assert [p.name for p in pf.properties] == NAMES
    for p in pf.properties:
        e = EXP["properties"][p.name]
        rr, t = e["rent_roll"], e["t12"]
        assert metric(p, "Total units") == rr["total_units"]
        assert metric(p, "Occupied units") == rr["occupied"]
        assert metric(p, "Vacant units") == rr["vacant"]
        assert metric(p, "Market rent, all units (monthly)") == pytest.approx(rr["market_rent_monthly"])
        assert metric(p, "In-place rent, occupied units (monthly)") == pytest.approx(rr["inplace_rent_occupied"])
        assert metric(p, "Total income (T-12)") == pytest.approx(t["total_income"], abs=0.01)
        assert metric(p, "Total operating expenses (T-12)") == pytest.approx(t["total_expenses"], abs=0.01)
        assert metric(p, "NOI (T-12)") == pytest.approx(t["noi"], abs=0.01)
        assert {it.label: it.category for it in p.report.t12.items} == t["lines"]  # capex and interest stay below NOI
        assert p.report.rent_roll.as_of.isoformat() == EXP["as_of"]
        assert not p.report.errors, p.report.errors
        assert not [x for x in p.report.flags if x.severity == "warning"], [x.message for x in p.report.flags if x.severity == "warning"]


def test_property_total_rows_tie_out_like_a_one_property_file(pf):
    q = pf.properties[0]
    msgs = [x.message for x in q.report.flags if x.severity == "info"]
    assert any(m.startswith("Total market rent ties to the file's total row") for m in msgs)  # the 'Total qlnrdg' row


# ---------- the seller's roll-ups are tie-outs


def test_grand_total_and_consolidated_statement_tie_out(pf):
    msgs = [x.message for x in pf.flags]
    assert sum("grand total" in m and "ties to the properties' own Total rows" in m for m in msgs) == 3  # sq ft, market, in-place
    assert sum("'Consolidated' total" in m and "ties to the properties added up" in m for m in msgs) == 3  # income, expenses, NOI
    assert not pf.errors


def test_a_grand_total_that_is_off_is_an_error():
    pf = process_portfolio(rent_rolls=[f(FIX / "rent-roll-bad-grand-total.xlsx")], t12s=[f(PKG / OWNER)])
    errs = [x for x in pf.flags if x.severity == "error"]
    want = EXP["properties"]["Quillon Ridge"]["rent_roll"]["market_rent_monthly"] + EXP["properties"]["Brannock Court"]["rent_roll"]["market_rent_monthly"]
    assert len(errs) == 1 and errs[0].ref == "Rent Roll!G196"
    assert f"{want:,.2f}" in errs[0].message and f"{want + 100:,.2f}" in errs[0].message


def test_a_consolidated_statement_that_is_off_is_an_error():
    wb = load_workbook(PKG / OWNER)
    ws = wb["Consolidated"]
    row = next(r for r in ws.iter_rows() if r[1].value == "Payroll")
    row[2].value += 500.0  # one month of consolidated payroll no longer matches the three properties
    buf = io.BytesIO()
    wb.save(buf)
    pf = process_portfolio(rent_rolls=[f(PKG / COMBINED), f(PKG / TESSALY)], t12s=[(buf.getvalue(), OWNER)])
    errs = [x.message for x in pf.flags if x.severity == "error"]
    assert any("total expenses" in m for m in errs) and any("total NOI" in m for m in errs)


# ---------- pairing


def test_names_pair_loosely_but_never_on_a_short_word():
    assert same_property("qlnrdg - Quillon Ridge", "Quillon Ridge")
    assert same_property("Quillon Ridge (qlnrdg)", "qlnrdg")
    assert same_property("qlnrdg - Quillon Ridge", "Quillon Ridge Apartments")
    assert not same_property("Quillon Ridge", "Ridge Point")
    assert not same_property("Oak Park", "Elm Park")
    assert not same_property("The Oaks", "The Elms")


def test_a_property_with_no_t12_is_kept_and_flagged():
    pf = process_portfolio(rent_rolls=[f(PKG / COMBINED), f(PKG / TESSALY)], t12s=[f(FIX / "t12-stacked.xlsx")])
    assert len(pf.properties) == 3 and all(p.report.t12 for p in pf.properties)
    pf = process_portfolio(rent_rolls=[f(PKG / COMBINED)], t12s=[f(PKG / OWNER)])
    tess = next(p for p in pf.properties if p.name == "Tessaly Gardens")
    assert tess.report.rent_roll is None and tess.report.t12 is not None
    assert any(x.severity == "warning" and "No rent roll for 'Tessaly Gardens'" in x.message for x in pf.flags)


def test_files_that_name_no_property_are_not_paired_by_guess():
    """Two unnamed rent rolls and two unnamed T-12s: order is not a reason to pair them."""
    larkspur = ROOT / "samples"
    plain_rr = b"Unit,Status,Market Rent,Rent\n101,Occupied,1000,950\n102,Vacant,1000,\n103,Occupied,1100,1100\n"
    pf = process_portfolio(rent_rolls=[(plain_rr, "a.csv"), (plain_rr, "b.csv")],
                           t12s=[f(larkspur / "larkspur-flats-t12.csv"), f(larkspur / "larkspur-flats-t12.xlsx")])
    assert all(p.report.rent_roll is None or p.report.t12 is None for p in pf.properties)
    assert sum("couldn't be paired" in x.message for x in pf.flags) == 2


def test_hand_pairs_and_one_property_each():
    with pytest.raises(ValueError, match="holds several properties"):
        process_portfolio(pairs=[(f(PKG / TESSALY), f(PKG / OWNER))])
    pf = process_portfolio(pairs=[(f(ROOT / "samples" / "larkspur-flats-rent-roll.xlsx"), f(ROOT / "samples" / "larkspur-flats-t12.xlsx"))])
    assert len(pf.properties) == 1 and pf.properties[0].report.rent_roll and pf.properties[0].report.t12


# ---------- the workbook


def test_portfolio_column_adds_the_properties_up(pf):
    wb = load_workbook(io.BytesIO(to_portfolio_workbook(pf)), data_only=True)
    ws = wb["Portfolio"]
    tot = EXP["totals"]
    col = {ws.cell(row=10, column=c).value: c for c in range(2, 7)}
    pc = col["Portfolio"]
    row = {ws.cell(row=r, column=1).value: r for r in range(11, 50) if ws.cell(row=r, column=1).value}
    assert [ws.cell(row=11, column=c).value for c in range(2, pc)] == NAMES
    assert ws.cell(row=row["Units"], column=pc).value == tot["total_units"]
    assert ws.cell(row=row["Occupied units"], column=pc).value == tot["occupied"]
    assert ws.cell(row=row["Market rent, all units (monthly)"], column=pc).value == pytest.approx(tot["market_rent_monthly"])
    assert ws.cell(row=row["In-place rent, occupied units (monthly)"], column=pc).value == pytest.approx(tot["inplace_rent_occupied"])
    assert ws.cell(row=row["Total income (T-12)"], column=pc).value == pytest.approx(tot["total_income"], abs=0.01)
    assert ws.cell(row=row["Total operating expenses (T-12)"], column=pc).value == pytest.approx(tot["total_expenses"], abs=0.01)
    assert ws.cell(row=row["NOI (T-12)"], column=pc).value == pytest.approx(tot["noi"], abs=0.01)
    for k, name in enumerate(NAMES):
        assert ws.cell(row=row["NOI (T-12)"], column=2 + k).value == pytest.approx(EXP["properties"][name]["t12"]["noi"], abs=0.01)
    assert wb.sheetnames == ["Summary", "Deal Summary", "Portfolio", "Pro Forma", "Rent Roll Analytics", "P1 Rent Roll", "P1 T-12", "P2 Rent Roll", "P2 T-12",
                             "P3 Rent Roll", "P3 T-12", "Flags", "Sources"]
    assert wb["Summary"]["B5"].value == "Calder Valley Portfolio"
    assert wb["P1 Rent Roll"]["H6"].value == "Rent Roll!A7"  # each unit keeps its source row


def test_blank_inputs_assume_nothing(pf):
    wb = load_workbook(io.BytesIO(to_portfolio_workbook(pf)), data_only=True)
    ds = {r[0].value: r[1].value for r in wb["Deal Summary"].iter_rows(min_row=8) if r[0].value}
    assert ds["Price"] in (None, "") and ds["Loan"] in (None, "") and ds["Levered IRR"] in (None, "")
    assert ds["NOI (T-12)"] == pytest.approx(EXP["totals"]["noi"], abs=0.01)
    assert ds["Properties"] == 3


@needs_lo
def test_every_formula_recalculates_to_the_same_number(pf):
    book = build_portfolio(pf)
    wb = recalculated(book.save(with_cache=False))
    wrong = []
    for title, cache in book.cache.items():
        for ref, want in cache.items():
            got = wb[title][ref].value
            if want in ("", None) and got in ("", None):
                continue
            if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(want - got) <= 1e-6 * max(1.0, abs(want)):
                continue
            if want != got:
                wrong.append((title, ref, want, got))
    assert sum(len(c) for c in book.cache.values()) > 250
    assert not wrong, wrong[:10]


PRICE, LOAN, BRANNOCK_PRICE = 40_000_000, 26_000_000, 9_000_000
G_INC, G_EXP, EXIT, SELL, CLOSING, RESERVE, RATE, AMORT, IO = 0.03, 0.025, 0.055, 0.02, 400_000, 300, 0.06, 30, 2


@pytest.fixture(scope="module")
def priced(pf):
    """The workbook with a price, a loan, Brannock's own price and pro forma inputs typed, recalculated in LibreOffice."""
    wb = load_workbook(io.BytesIO(to_portfolio_workbook(pf, cached_values=False)))
    wb["Portfolio"]["B6"], wb["Portfolio"]["B7"], wb["Portfolio"]["C35"] = PRICE, LOAN, BRANNOCK_PRICE
    for r, v in zip(range(6, 16), (G_INC, G_EXP, EXIT, SELL, CLOSING, RESERVE, RATE, AMORT, IO, 5)):
        wb["Pro Forma"].cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@needs_lo
def test_price_and_loan_split_by_hand(priced):
    ws = recalculated(priced)["Portfolio"]
    noi = {n: EXP["properties"][n]["t12"]["noi"] for n in NAMES}
    rest = noi["Quillon Ridge"] + noi["Tessaly Gardens"]
    price = {"Quillon Ridge": (PRICE - BRANNOCK_PRICE) * noi["Quillon Ridge"] / rest, "Brannock Court": BRANNOCK_PRICE,
             "Tessaly Gardens": (PRICE - BRANNOCK_PRICE) * noi["Tessaly Gardens"] / rest}
    for k, n in enumerate(NAMES):
        c = 2 + k
        assert ws.cell(row=37, column=c).value == pytest.approx(price[n], abs=0.01)
        assert ws.cell(row=39, column=c).value == pytest.approx(noi[n] / price[n])
        assert ws.cell(row=42, column=c).value == pytest.approx(LOAN * price[n] / PRICE, abs=0.01)  # the loan follows the price
        assert ws.cell(row=38, column=c).value == pytest.approx(price[n] / EXP["properties"][n]["rent_roll"]["total_units"])
    assert ws["E37"].value == pytest.approx(PRICE) and ws["E42"].value == pytest.approx(LOAN)
    assert ws["E45"].value == pytest.approx(0, abs=0.01) and ws["E46"].value == pytest.approx(0, abs=0.01)


@needs_lo
def test_split_by_units(pf):
    wb = load_workbook(io.BytesIO(to_portfolio_workbook(pf, cached_values=False)))
    wb["Portfolio"]["B6"], wb["Portfolio"]["B8"] = PRICE, "units"
    buf = io.BytesIO()
    wb.save(buf)
    ws = recalculated(buf.getvalue())["Portfolio"]
    units = EXP["totals"]["total_units"]
    for k, n in enumerate(NAMES):
        assert ws.cell(row=37, column=2 + k).value == pytest.approx(PRICE * EXP["properties"][n]["rent_roll"]["total_units"] / units)


@needs_lo
def test_pro_forma_by_hand(priced):
    wb = recalculated(priced)
    pf_ws, ds = wb["Pro Forma"], wb["Deal Summary"]
    t = EXP["totals"]
    inc = [t["total_income"] * (1 + G_INC) ** n for n in range(6)]
    exp = [t["total_expenses"] * (1 + G_EXP) ** n for n in range(6)]
    noi = [a - b for a, b in zip(inc, exp)]
    i = RATE / 12
    pmt = LOAN * i / (1 - (1 + i) ** -(AMORT * 12))
    debt = [LOAN * RATE] * IO + [pmt * 12] * (5 - IO)
    k = (5 - IO) * 12
    balance = LOAN * (1 + i) ** k - pmt * ((1 + i) ** k - 1) / i
    reserves = RESERVE * t["total_units"]
    cfb = [noi[n] - reserves for n in range(5)]
    cfa = [cfb[n] - debt[n] for n in range(5)]
    sale = noi[5] / EXIT
    net_sale = sale - sale * SELL - balance
    unlev = [-(PRICE + CLOSING)] + cfb[:4] + [cfb[4] + sale - sale * SELL]
    lev = [-(PRICE + CLOSING - LOAN)] + cfa[:4] + [cfa[4] + net_sale]
    rows = {pf_ws.cell(row=r, column=1).value: r for r in range(17, 70) if pf_ws.cell(row=r, column=1).value}
    assert [pf_ws.cell(row=rows["Net operating income"], column=c).value for c in range(3, 9)] == pytest.approx(noi, abs=0.01)
    assert [pf_ws.cell(row=rows["Debt service"], column=c).value for c in range(3, 8)] == pytest.approx(debt, abs=0.01)
    assert pf_ws.cell(row=rows["Sale price (next year's NOI / exit cap)"], column=2).value == pytest.approx(sale, abs=0.01)
    assert pf_ws.cell(row=rows["Net sale proceeds"], column=2).value == pytest.approx(net_sale, abs=0.01)
    by_prop = sum(pf_ws.cell(row=rows[f"  {n}"], column=2).value for n in NAMES)
    assert by_prop == pytest.approx(sale, abs=0.01)  # the properties' exit values add up to the portfolio sale
    d = {r[0].value: r[1].value for r in ds.iter_rows(min_row=8) if r[0].value}
    assert d["Unlevered IRR"] == pytest.approx(irr(unlev), abs=1e-6)
    assert d["Levered IRR"] == pytest.approx(irr(lev), abs=1e-6)
    assert d["Equity multiple"] == pytest.approx(sum(lev[1:]) / -lev[0])
    assert d["DSCR, year 1"] == pytest.approx(cfb[0] / debt[0])
    assert d["Equity required"] == pytest.approx(PRICE + CLOSING - LOAN)


@needs_lo
def test_recategorizing_a_line_moves_portfolio_noi(pf):
    wb = load_workbook(io.BytesIO(to_portfolio_workbook(pf, cached_values=False)))
    ws = wb["P2 T-12"]
    row = next(r for r in ws.iter_rows(min_row=6) if r[0].value == "Repairs & Maintenance")
    row[2].value = "Below NOI (capex, reserves, debt, non-operating)"
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    noi = {r[0].value: r[1].value for r in out["Deal Summary"].iter_rows(min_row=8) if r[0].value}["NOI (T-12)"]
    assert noi == pytest.approx(EXP["totals"]["noi"] + row[4].value, abs=0.01)


# ---------- memo, deck, saved deals


@needs_lo
def test_memo_deck_and_saved_deal_read_the_portfolio(priced, tmp_path):
    from oyu.deals import Workspace
    from oyu.deck import to_pptx
    from oyu.report import build_memo, load_model, to_markdown

    m = load_model(priced, "calder.xlsx")
    assert m.is_portfolio
    memo = build_memo(m)
    assert memo.subtitle == "Investment committee memo: a portfolio of 3 properties"
    md = to_markdown(memo)
    assert "## Properties in the portfolio" in md and "not in this workbook" not in md
    sec = dict(memo.sections)["Properties in the portfolio"]
    table = sec[1]
    assert table.header == ["", *NAMES, "Portfolio"]
    noi_row = next(r for r in table.rows if r[0].value.startswith("NOI"))
    assert [c.value for c in noi_row[1:]] == pytest.approx([EXP["properties"][n]["t12"]["noi"] for n in NAMES] + [EXP["totals"]["noi"]], abs=0.01)
    assert noi_row[1].ref == "Portfolio!B28"
    from pptx import Presentation

    prs = Presentation(io.BytesIO(to_pptx(m)))
    texts = [sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame]
    assert "Properties in the portfolio" in texts
    from oyu.report import recalculate

    ws = Workspace(tmp_path)
    d = ws.save(recalculate(priced), "calder.xlsx")  # saved deals need a workbook with results, like Excel saves
    assert d["name"] == "Calder Valley Portfolio"
    figs = d["versions"][-1]["figs"]
    assert figs["noi_t12"]["value"] == pytest.approx(EXP["totals"]["noi"], abs=0.01)
    assert figs["price"]["value"] == PRICE and figs["units"]["value"] == EXP["totals"]["total_units"]


# ---------- command line and web


def test_cli_writes_the_portfolio_and_each_property(tmp_path, capsys):
    from oyu.portfolio_cli import main

    out = tmp_path / "calder.xlsx"
    code = main(["--rent-roll", str(PKG / COMBINED), "--rent-roll", str(PKG / TESSALY), "--t12", str(PKG / OWNER), "--out", str(out)])
    assert code == 0
    assert out.exists()
    names = sorted(p.name for p in tmp_path.iterdir())
    assert names == ["calder - P1 Quillon Ridge underwriting.xlsx", "calder - P2 Brannock Court underwriting.xlsx",
                     "calder - P3 Tessaly Gardens underwriting.xlsx", "calder.xlsx"]
    one = load_workbook(tmp_path / "calder - P2 Brannock Court underwriting.xlsx", data_only=True)
    assert one["Summary"]["B5"].value == "brnkct - Brannock Court"  # each property's own full model, named as printed
    assert "3 properties, 0 errors, " in capsys.readouterr().out


def test_web_portfolio_is_self_host_only_and_stores_nothing():
    from oyu import web

    c = TestClient(web.app)
    files = [("rent_roll", (n, (PKG / n).read_bytes())) for n in (COMBINED, TESSALY)] + [("t12", (OWNER, (PKG / OWNER).read_bytes()))]
    r = c.post("/api/portfolio/review", files=files)
    assert r.status_code == 200
    assert [p["name"] for p in r.json()["properties"]] == NAMES and r.json()["errors"] == 0
    r = c.post("/api/portfolio", files=files, data={"name": "Calder Valley Portfolio"})
    assert r.status_code == 200 and r.headers["content-type"] == "application/zip"
    assert zipfile.ZipFile(io.BytesIO(r.content)).namelist() == [
        "Calder Valley Portfolio underwriting.xlsx", "properties/P1 Quillon Ridge underwriting.xlsx",
        "properties/P2 Brannock Court underwriting.xlsx", "properties/P3 Tessaly Gardens underwriting.xlsx"]
    assert "Underwrite a portfolio" in web.render_page()
    assert "Underwrite a portfolio" not in web.render_page(topbar="x", scrub=False, scans=False)  # what the hosted app renders
    assert c.get("/portfolio").status_code == 200
