"""The Rent Roll Analytics tab: leasing, loss-to-lease, rollover, concessions and delinquency, by floorplan and month.

The small rent roll below is made up in the test, as of Nov 30, 2026 (recent window: lease starts after Sep 1, 2026
through Nov 30, 2026). Every expected number is worked out by hand from it.

  unit plan market rent  prior move-in     start       end         status    conc  balance
  1    A    1,000  950   900   10/01/2026  10/01/2026  09/30/2027  Occupied  50    0       new, recent, 12-month term
  2    A    1,000  1,000 980   01/01/2024  11/01/2026  10/31/2027  Occupied  0     2,100   renewal, recent
  3    A    1,000  900   -     03/01/2025  03/01/2026  08/31/2026  Occupied  0     0       renewal, past its end (holdover), 6-month term
  4    B    1,500  1,400 -     06/01/2026  06/01/2026  11/30/2026  Occupied  100   700     new, ends in the as-of month, 6-month term
  5    B    1,500  1,450 1,500 11/15/2026  11/15/2026  11/14/2027  Occupied  25    0       new, recent, ends 12+ months out
  6    B    1,500  1,500 -     01/01/2023  01/01/2026  MTM         Occupied  0     0       renewal, month-to-month
  7    B    1,500  -     -     -           -           -           Vacant    -     300     owes with no rent

  Loss-to-lease: A = 50 + 0 + 100 = 150 on 3,000 of market (5%); B = 100 + 50 + 0 = 150 on 4,500; total 300, half each.
  In-place: A avg (950 + 1,000 + 900) / 3 = 950; B avg (1,400 + 1,450 + 1,500) / 3 = 1,450; all = 7,200.
  Recent: A new = unit 1 (950, 0%), A renewal = unit 2 (1,000 / 950 - 1), A all = 975 / 950 - 1; B new = unit 5 (1,450, 0%).
    Weighted: new 0%, renewal 1,000 / 950 - 1, all (2 x (975 / 950 - 1) + 0) / 3.
    Trade-out vs prior: A = (950 + 1,000) / (900 + 980) - 1; B = 1,450 / 1,500 - 1.
  Rolling within 90 days (to Feb 28, 2027): MTM unit 6 (1,500) + holdover unit 3 (900) + unit 4 (1,400) = 3,800 / 7,200.
  Terms: units 3 and 4 run 6 months (2,300 of rent), units 1, 2, 5 run 12 months; unit 6 is month-to-month (left out).
  Concessions 175 a month: unit 4 ends Nov 2026 (100), unit 1 ends Sep 2027 (50), unit 5 ends Nov 2027 = 12+ months (25).
    Burning off within 12 months = 150 = 150 / 175.
  Balances 3,100: unit 2 owes 2.1 months of rent, unit 4 half a month, unit 7 has no rent. Top 10 = all of it.
"""

from __future__ import annotations

import io
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.analytics_tab import KEY, SHEET
from oyu.pipeline import process
from oyu.workbook import build

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "samples"
W = SAMPLES / "wrenfield-commons"
AS_OF = date(2026, 11, 30)
HEAD = ["Unit", "Floorplan", "Market Rent", "Lease Rent", "Prior Rent", "Move In", "Lease Start", "Lease End", "Status", "Concession", "Balance"]
ROWS = [
    [1, "A", 1000, 950, 900, "10/01/2026", "10/01/2026", "09/30/2027", "Occupied", 50, 0],
    [2, "A", 1000, 1000, 980, "01/01/2024", "11/01/2026", "10/31/2027", "Occupied", 0, 2100],
    [3, "A", 1000, 900, "", "03/01/2025", "03/01/2026", "08/31/2026", "Occupied", 0, 0],
    [4, "B", 1500, 1400, "", "06/01/2026", "06/01/2026", "11/30/2026", "Occupied", 100, 700],
    [5, "B", 1500, 1450, 1500, "11/15/2026", "11/15/2026", "11/14/2027", "Occupied", 25, 0],
    [6, "B", 1500, 1500, "", "01/01/2023", "01/01/2026", "MTM", "Occupied", 0, 0],
    [7, "B", 1500, "", "", "", "", "", "Vacant", "", 300],
]


def _file(p: Path) -> tuple[bytes, str]:
    return p.read_bytes(), p.name


def small():
    data = "\n".join(",".join(str(c) for c in r) for r in [HEAD] + ROWS).encode()
    return process(rent_roll=(data, "rr.csv"), as_of=AS_OF)


def wrenfield():
    return process(rent_roll=_file(W / "wrenfield-commons-rent-roll.xlsx"), t12=_file(W / "wrenfield-commons-t12.xlsx"),
                   ar=_file(W / "wrenfield-commons-ar-aging.xlsx"))


HOLLIS = SAMPLES / "hollis-park"


def hollis():
    return process(rent_roll=_file(HOLLIS / "hollis-park-rent-roll.xlsx"))


def larkspur():
    return process(rent_roll=_file(SAMPLES / "larkspur-flats-rent-roll.xlsx"), t12=_file(SAMPLES / "larkspur-flats-t12.xlsx"), as_of=AS_OF)


class Tab:
    """The analytics tab with the values stored for each formula."""

    def __init__(self, rep):
        self.book = build(rep)
        self.ws = self.book.wb[SHEET]
        self.cache = self.book.cache[SHEET]

    def v(self, coord: str):
        return self.cache.get(coord, self.ws[coord].value)

    def row(self, label: str, after: str | None = None) -> int:
        start = self.row(after) if after else 1
        for r in range(start, self.ws.max_row + 1):
            if self.ws.cell(row=r, column=1).value == label:
                return r
        raise KeyError(label)

    def key(self, k: str):
        return self.v(f"B{self.row(KEY[k])}")

    def cols(self, header_first: str, after: str) -> dict[str, str]:
        r = self.row(header_first, after)
        return {self.ws.cell(row=r, column=c).value: self.ws.cell(row=r, column=c).column_letter
                for c in range(1, self.ws.max_column + 1) if self.ws.cell(row=r, column=c).value}

    def cell(self, label: str, header: str, section: str, header_first: str = "Floorplan"):
        c = self.cols(header_first, section)
        r = self.row(label, section)
        return self.v(f"{c[header]}{r}")


# ---------- the small rent roll, by hand ----------

def test_occupancy_and_loss_to_lease_by_floorplan_by_hand():
    t = Tab(small())
    occ = "Occupancy and leasing by floorplan"
    assert (t.cell("A", "Units", occ), t.cell("A", "Occupied", occ), t.cell("B", "Units", occ), t.cell("B", "Vacant", occ)) == (3, 3, 4, 1)
    assert t.cell("B", "Physical occupancy", occ) == pytest.approx(0.75)
    sec = "Loss-to-lease by floorplan (occupied units with a market and in-place rent)"
    assert t.cell("A", "Loss-to-lease (monthly)", sec) == pytest.approx(150)
    assert t.cell("A", "Loss-to-lease %", sec) == pytest.approx(0.05)
    assert t.cell("B", "Market rent (monthly)", sec) == pytest.approx(4500)
    assert t.cell("B", "Loss-to-lease (annual)", sec) == pytest.approx(1800)
    assert t.cell("A", "Share of total loss-to-lease", sec) == pytest.approx(0.5)
    assert t.cell("Total", "Share of total loss-to-lease", sec) == "Ties to the Summary"
    # Leased % needs notice / pre-lease words: not shown, and said why
    assert t.key("leased") is None
    assert "Not shown" in t.ws.cell(row=t.row(KEY["leased"]), column=3).value


def test_recent_leases_against_their_own_floorplan_and_the_prior_lease():
    t = Tab(small())
    sec = "Recent leases (last 90 days) vs in-place rent of the same floorplan"
    c = t.cols("Floorplan", sec)
    a = t.row("A", sec)
    assert t.v(f"{c['Avg in-place rent (all occupied)']}{a}") == pytest.approx(950)
    head = [h for h in c if h]
    vs = [c[h] for h in head if h == "vs in-place"]  # new, renewal, all (in that order)
    assert len(vs) == 1  # same header text three times: the dict keeps the last; read the row instead
    row = [t.v(f"{chr(64 + i)}{a}") for i in range(1, 13)]
    # Floorplan, base, new n, new avg, new vs, ren n, ren avg, ren vs, all n, all avg, all vs, trade-out
    assert row[2:5] == [1, 950, pytest.approx(0)]
    assert row[5:8] == [1, 1000, pytest.approx(1000 / 950 - 1)]
    assert row[8:11] == [2, 975, pytest.approx(975 / 950 - 1)]
    assert row[11] == pytest.approx(1950 / 1880 - 1)
    b = t.row("B", sec)
    assert t.v(f"L{b}") == pytest.approx(1450 / 1500 - 1)
    assert t.v(f"F{b}") == 0 and t.v(f"H{b}") == ""  # no renewal in B: blank, not 0%
    assert t.key("new_vs") == pytest.approx(0)
    assert t.key("ren_vs") == pytest.approx(1000 / 950 - 1)
    assert t.key("all_vs") == pytest.approx((2 * (975 / 950 - 1)) / 3)
    assert t.key("trade_new") == pytest.approx((950 + 1450) / (900 + 1500) - 1)
    assert t.key("trade_ren") == pytest.approx(1000 / 980 - 1)


def test_leasing_by_month_counts_new_and_renewals_where_they_started():
    t = Tab(small())
    sec = "Leasing activity: leases still in place, by the month they started (last 12 months)"
    top = t.row(sec) + 2
    months = {t.v(f"A{r}"): r for r in range(top, top + 12)}
    assert list(months)[0] == date(2025, 12, 1) and list(months)[-1] == date(2026, 11, 1)
    nov, octo, jun = months[date(2026, 11, 1)], months[date(2026, 10, 1)], months[date(2026, 6, 1)]
    # New leases, avg, renewals, avg, all, avg, vs market, with a prior, trade-out
    assert [t.v(f"{c}{nov}") for c in "BCDEFG"] == [1, 1450, 1, 1000, 2, 1225]
    assert t.v(f"H{nov}") == pytest.approx(2450 / 2500 - 1)
    assert t.v(f"J{nov}") == pytest.approx(2450 / 2480 - 1)
    assert [t.v(f"{c}{octo}") for c in "BDF"] == [1, 0, 1]
    assert t.v(f"B{jun}") == 1 and t.v(f"I{jun}") == 0


def test_expirations_by_floorplan_mtm_exposure_and_terms():
    t = Tab(small())
    sec = "Lease expirations by month and floorplan (occupied units; count of leases)"
    c = t.cols("Lease ends", sec)
    assert (t.cell("Expired / month-to-month", "A", sec, "Lease ends"), t.cell("Expired / month-to-month", "B", sec, "Lease ends")) == (1, 1)
    assert t.cell("12+ months", "B", sec, "Lease ends") == 1
    tot = t.row("Total (equals occupied units)", sec)
    assert t.v(f"{c['Total']}{tot}") == 6
    assert t.v(f"{c['In-place rent expiring (monthly)']}{tot}") == pytest.approx(7200)
    first = t.row(sec) + 2
    nov = first + 1  # the as-of month comes right after the expired row
    assert t.v(f"A{nov}") == date(2026, 11, 1) and t.v(f"{c['B']}{nov}") == 1
    mtm = "Month-to-month and near-term exposure (occupied units)"
    assert t.cell("Marked month-to-month", "In-place rent (monthly)", mtm, "Group") == pytest.approx(1500)
    assert t.cell("Past lease end (holdover)", "In-place rent (monthly)", mtm, "Group") == pytest.approx(900)
    assert t.cell("Lease ends in the next 90 days", "Leases", mtm, "Group") == 1
    assert t.key("near") == pytest.approx(3800 / 7200)
    terms = "Lease terms (occupied units with a start and end date, not month-to-month)"
    assert t.cell("6 to 11 months", "Leases", terms, "Lease term") == 2
    assert t.cell("12 months", "Leases", terms, "Lease term") == 3
    assert t.cell("Under 6 months", "Leases", terms, "Lease term") == 0
    assert t.key("short") == pytest.approx(2300 / 7200)


def test_concessions_burn_off_and_delinquency_by_hand():
    t = Tab(small())
    sec = "Concessions burning off, by the month the lease ends (occupied units)"
    assert t.cell("12+ months", "Concession ending (monthly)", sec, "Lease ends") == pytest.approx(25)
    assert t.cell("Total (equals concessions on occupied units)", "% of all concessions", sec, "Lease ends") == "Ties to the Summary"
    assert t.key("burn") == pytest.approx(150)
    assert t.key("burn_pct") == pytest.approx(150 / 175)
    d = "Delinquency on the rent roll: balances owed, by months of rent"
    assert t.cell("2 to 3 months", "Owed", d, "Balance owed") == pytest.approx(2100)
    assert t.cell("Under 1 month's rent", "Owed", d, "Balance owed") == pytest.approx(700)
    assert t.cell("No in-place rent (vacant, model, no rent shown)", "Owed", d, "Balance owed") == pytest.approx(300)
    assert t.cell("Total owed", "Owed", d, "Balance owed") == pytest.approx(3100)
    assert t.key("top_owed") == pytest.approx(1)
    top = t.row("Unit", d) + 1
    assert (t.v(f"A{top}"), t.v(f"C{top}"), t.v(f"E{top}")) == ("2", 2100, pytest.approx(2.1))
    assert t.ws[f"A{top}"].value.startswith("='Rent Roll (clean)'!")  # a link to the unit's row, not a copied number
    assert t.key("ar_60") is None  # no A/R aging uploaded


# ---------- the sample deals ----------

def test_wrenfield_ties_to_its_answer_key():
    exp = __import__("json").loads((W / "expected.json").read_text())["rent_roll"]
    t = Tab(wrenfield())
    occ = "Occupancy and leasing by floorplan"
    tot = t.row("Total", occ)
    c = t.cols("Floorplan", occ)
    assert t.v(f"{c['Units']}{tot}") == exp["total_units"]
    assert t.v(f"{c['Occupied']}{tot}") == exp["occupied"]
    assert t.v(f"{c['Vacant']}{tot}") == exp["vacant"]
    assert t.v(f"{c['Vacant, pre-leased']}{tot}") == exp["vacant_leased"]
    # 8 units on notice, 2 of them re-leased (ANSWER_KEY.md)
    assert t.v(f"{c['On notice, not re-leased']}{tot}") == exp["notice"] - 2
    sec = "Lease expirations by month and floorplan (occupied units; count of leases)"
    c = t.cols("Lease ends", sec)
    r = t.row("Total (equals occupied units)", sec)
    assert t.v(f"{c['Total']}{r}") == exp["occupied"]
    assert t.v(f"{c['In-place rent expiring (monthly)']}{r}") == pytest.approx(exp["inplace_rent_occupied"])
    assert sum(t.v(f"{c[p]}{r}") for p in c if p not in ("Lease ends", "Total", "In-place rent expiring (monthly)")) == exp["occupied"]
    mtm = "Month-to-month and near-term exposure (occupied units)"
    assert t.cell("Marked month-to-month", "Leases", mtm, "Group") == exp["month_to_month_fee_units"]
    assert t.cell("Marked month-to-month", "Leases", mtm, "Group") + t.cell("Past lease end (holdover)", "Leases", mtm, "Group") == exp["leases_past_end"]
    burn = "Concessions burning off, by the month the lease ends (occupied units)"
    r = t.row("Total (equals concessions on occupied units)", burn)
    assert t.v(f"C{r}") == pytest.approx(exp["concessions_monthly"])
    d = "Delinquency on the rent roll: balances owed, by months of rent"
    assert t.cell("Total owed", "Owed", d, "Balance owed") == pytest.approx(exp["balance_owed"])
    assert t.key("owed") == pytest.approx(exp["balance_owed"])
    # A/R: the top 10 current residents, linked to the AR Aging tab
    assert t.key("ar_top") is not None and 0 < t.key("ar_top") <= 1
    assert t.key("ar_60") is not None
    sec = "Loss-to-lease by floorplan (occupied units with a market and in-place rent)"
    assert t.cell("Total", "Share of total loss-to-lease", sec) == "Ties to the Summary"
    # no prior rent column: trade-outs are said to be missing, never estimated
    assert t.key("trade_new") is None and t.key("trade_all") is None
    assert any("prior rent" in (t.ws.cell(row=r, column=1).value or "") for r in range(1, 40))


def test_larkspur_shows_what_it_has_and_says_what_it_doesnt():
    exp = __import__("json").loads((SAMPLES / "expected.json").read_text())["rent_roll"]
    t = Tab(larkspur())
    occ = "Occupancy and leasing by floorplan"
    c = t.cols("Floorplan", occ)
    tot = t.row("Total", occ)
    assert t.v(f"{c['Units']}{tot}") == exp["total_units"]
    assert t.v(f"{c['On notice, not re-leased']}{tot}") == exp["on_notice"]
    sec = "Loss-to-lease by floorplan (occupied units with a market and in-place rent)"
    assert t.v(f"E{t.row('Total', sec)}") == pytest.approx(exp["loss_to_lease_monthly"])
    # no move-in date or lease type: no new / renewal split, no trade-outs, no concessions or balances
    assert t.key("new_vs") is None and t.key("ren_vs") is None and t.key("all_vs") is not None
    assert t.key("burn") is None and t.key("owed") is None
    mtm = "Month-to-month and near-term exposure (occupied units)"
    assert t.cell("Marked month-to-month", "Leases", mtm, "Group") + t.cell("Past lease end (holdover)", "Leases", mtm, "Group") == exp["expired_mtm"]


@needs_lo
@pytest.mark.parametrize("which", ["small", "wrenfield", "larkspur", "hollis"])
def test_every_analytics_formula_recalculates_to_the_same_number(which):
    rep = {"small": small, "wrenfield": wrenfield, "larkspur": larkspur, "hollis": hollis}[which]()
    book = build(rep)
    wb = recalculated(book.save(with_cache=False))
    wrong = []
    for ref, want in book.cache[SHEET].items():
        got = wb[SHEET][ref].value
        if hasattr(got, "date") and isinstance(want, date):
            got = got.date()
        if want in ("", None) and got in ("", None):
            continue
        if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(want - got) <= 1e-6 * max(1.0, abs(want)):
            continue
        if want != got:
            wrong.append((ref, want, got))
    assert len(book.cache[SHEET]) > 100
    assert not wrong, wrong[:10]


def test_no_rent_roll_no_tab():
    rep = process(t12=_file(SAMPLES / "larkspur-flats-t12.xlsx"))
    assert SHEET not in build(rep).wb.sheetnames


def test_saved_workbook_opens_with_the_tab_next_to_unit_mix():
    data = build(small()).save()
    names = load_workbook(io.BytesIO(data)).sheetnames
    assert names.index(SHEET) == names.index("Unit Mix") + 1


# ---------- portfolio roll-up (Calder Valley) ----------

CALDER = SAMPLES / "calder-valley-portfolio"


@pytest.fixture(scope="module")
def calder():
    from oyu.portfolio import process_portfolio

    return process_portfolio(rent_rolls=[_file(CALDER / "calder-valley-rent-roll-quillon-brannock.xlsx"), _file(CALDER / "calder-valley-rent-roll-tessaly.csv")],
                             t12s=[_file(CALDER / "calder-valley-t12-owner-package.xlsx")], name="Calder Valley Portfolio")


def _port_rows(book):
    from oyu.portfolio_analytics import SHEET as PS

    ws, cache = book.wb[PS], book.cache[PS]
    out = {}
    for r in range(1, ws.max_row + 1):
        lab = ws.cell(row=r, column=1).value
        if lab:
            out[lab.strip()] = [cache.get(f"{c}{r}", ws[f"{c}{r}"].value) for c in "BCDE"] + [ws[f"F{r}"].value]
    return out


def test_portfolio_analytics_add_up_to_the_answer_key(calder):
    from oyu.portfolio_book import build_portfolio

    exp = __import__("json").loads((CALDER / "expected.json").read_text())
    rows = _port_rows(build_portfolio(calder))
    names = [p.name for p in calder.properties]
    want_units = [exp["properties"][n]["rent_roll"]["total_units"] for n in names]
    want_rent = [exp["properties"][n]["rent_roll"]["inplace_rent_occupied"] for n in names]
    assert rows["Units"][:4] == want_units + [sum(want_units)]
    assert rows["In-place rent, occupied units (monthly)"][:4] == [pytest.approx(v) for v in want_rent + [sum(want_rent)]]
    # the Portfolio % comes from the sums, not an average of the three percentages
    num, den = rows["Leased units (occupied - notice + pre-leased)"], rows["Units"]
    assert rows["Leased %"][3] == pytest.approx(num[3] / den[3])
    # no prior rent, concessions or balances on these rent rolls: blank, and the Portfolio says why
    assert rows["Trade-out vs prior lease, recent leases"][:4] == [None, None, None, None]
    assert "can't be counted" in rows["Trade-out vs prior lease, recent leases"][4]
    assert rows["Balances owed (rent roll)"][:4] == [None, None, None, None]


@needs_lo
def test_portfolio_analytics_recalculate(calder):
    from oyu.portfolio_analytics import SHEET as PS
    from oyu.portfolio_book import build_portfolio

    book = build_portfolio(calder)
    wb = recalculated(book.save(with_cache=False))
    wrong = [(ref, want, wb[PS][ref].value) for ref, want in book.cache[PS].items()
             if not (want in ("", None) and wb[PS][ref].value in ("", None))
             and not (isinstance(want, (int, float)) and isinstance(wb[PS][ref].value, (int, float)) and abs(want - wb[PS][ref].value) <= 1e-6 * max(1, abs(want)))
             and want != wb[PS][ref].value]
    assert len(book.cache[PS]) > 40
    assert not wrong, wrong[:10]


def test_each_calder_property_gets_its_own_analytics_tab(calder):
    for p in calder.properties:
        t = Tab(p.report)
        occ = "Occupancy and leasing by floorplan"
        c = t.cols("Floorplan", occ)
        assert t.v(f"{c['Units']}{t.row('Total', occ)}") == len(p.report.rent_roll.units)


# ---------- IC memo and deck ----------

def test_memo_and_deck_carry_the_analytics_with_their_cells():
    from oyu.deck import to_pptx
    from oyu.report import Model, build_memo, to_markdown

    m = Model(build(small()).save(), "small.xlsx")
    md = to_markdown(build_memo(m))
    sec = md[md.index("## Rent roll analytics"):md.index("## In-place operations") if "## In-place operations" in md else None]
    assert f"Rent Roll Analytics!B{Tab(small()).row(KEY['near'])}" in sec
    assert "52.8%" in sec  # 3,800 / 7,200
    assert "Leased %" not in sec  # not shown on this rent roll, so not printed as a number
    assert "**Loss-to-lease by floorplan**" in sec
    from pptx import Presentation

    prs = Presentation(io.BytesIO(to_pptx(m)))
    titles = [sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame and sh.text_frame.text == "Rent roll analytics"]
    assert titles


def test_portfolio_memo_has_the_analytics_by_property(calder):
    from oyu.portfolio_book import build_portfolio
    from oyu.report import Model, build_memo, to_markdown

    md = to_markdown(build_memo(Model(build_portfolio(calder).save(), "calder.xlsx")))
    sec = md[md.index("## Rent roll analytics"):]
    assert "Quillon Ridge" in sec and "Rent Roll Analytics!E" in sec


# ---------- Hollis Park: a rent roll that prints the prior rent, so trade-outs are real ----------

def test_hollis_park_trade_outs_match_the_generator():
    """samples/hollis-park/expected.json is worked out by scripts/make_tradeout_sample.py from its own data."""
    from oyu.rentroll import trade_name

    exp = __import__("json").loads((HOLLIS / "expected.json").read_text())
    rep = hollis()
    m = {x.name: x.value for _, x in rep.metrics}
    rr = exp["rent_roll"]
    assert (m["Total units"], m["Occupied units"], m["Vacant units"]) == (rr["total_units"], rr["occupied"], rr["vacant"])
    assert m["In-place rent, occupied units (monthly)"] == pytest.approx(rr["inplace_rent_occupied"])
    assert m["Loss-to-lease (monthly)"] == pytest.approx(rr["loss_to_lease_monthly"])
    assert m["Units on notice, not re-leased"] == rr["on_notice_not_released"]
    assert m["Vacant units, pre-leased"] == rr["vacant_pre_leased"]
    assert (m["Month-to-month leases"], m["Leases past their end date (holdover)"]) == (rr["month_to_month"], rr["holdover"])
    assert m["Balances owed (total)"] == pytest.approx(rr["balance_owed"])
    for kind in ("New", "Renewal"):
        e = exp["trade_outs"][kind]
        assert m[trade_name(kind, "count")] == e["count"]
        assert m[trade_name(kind, "avg")] == pytest.approx(e["avg_rent"])
        assert m[trade_name(kind, "dollars")] == pytest.approx(e["avg_change"])
        assert m[trade_name(kind, "pct")] == pytest.approx(e["pct"])
    t = Tab(rep)
    assert t.key("trade_new") == pytest.approx(exp["trade_outs"]["New"]["pct"])
    assert t.key("trade_ren") == pytest.approx(exp["trade_outs"]["Renewal"]["pct"])
    assert t.key("burn") is not None and t.key("leased") is not None
    c = t.cols("Floorplan", "Occupancy and leasing by floorplan")
    assert t.v(f"{c['Units']}{t.row('Total', 'Occupancy and leasing by floorplan')}") == rr["total_units"]


# ---------- review screen ----------

def test_review_screen_shows_the_same_key_figures_as_the_workbook():
    from oyu.review import review_payload

    rep = hollis()
    got = {x["key"]: x for x in review_payload(rep)["analytics"]}
    t = Tab(rep)
    for k in ("trade_new", "trade_ren", "near", "burn", "top_owed"):
        assert got[k]["value"] == pytest.approx(t.key(k)), k
    exp = __import__("json").loads((HOLLIS / "expected.json").read_text())
    assert got["trade_new"]["text"] == f"{exp['trade_outs']['New']['pct']:+.1%}"
    assert "ar_60" not in got  # no A/R aging: not shown, not zero
    assert "leased" not in got  # already in the summary above it
    assert all(x["how"] and x["short"] for x in got.values())


def test_review_screen_leaves_analytics_empty_without_a_rent_roll():
    from oyu.review import review_payload

    assert review_payload(process(t12=_file(SAMPLES / "larkspur-flats-t12.xlsx")))["analytics"] == []


def test_web_page_has_the_analytics_block():
    from oyu.web import render_page

    page = render_page()
    assert 'id="analytics-block"' in page and "d.analytics" in page
