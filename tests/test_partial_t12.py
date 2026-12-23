"""Operating statements shorter than 12 months (year-to-date or short histories), read and labeled honestly.

The statement below is made up in the test. Every expected number is worked out by hand in the comments,
never by running the parser.

Jan-Jun 2026, six months:
  Gross Potential Rent   10,000 a month      -> 60,000   (x 12/6 = 120,000)
  Vacancy Loss             -500 a month      -> -3,000   (-6,000)
  Laundry Income            200 a month      ->  1,200   ( 2,400)
  Total income                                  58,200   (116,400)
  Repairs                 1,000 a month      ->  6,000
  Property Taxes          6,000 in June only ->  6,000
  Total operating expenses                      12,000   (24,000)
  NOI                                           46,200   (92,400)
  Net rental income (GPR + vacancy)             57,000   (114,000)
  T-3 (Apr-Jun) x 4: income 9,700 x 3 x 4 = 116,400; expenses (3,000 + 6,000) x 4 = 36,000; NOI 80,400
"""

from __future__ import annotations

import io
from datetime import date

import pytest
from openpyxl import load_workbook
from test_workbook import needs_lo, recalculated

from oyu.fill import link_values
from oyu.pipeline import process, to_workbook
from oyu.workbook import build

M6 = ["Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026"]
T6 = [
    ["Sample Six Month Statement"],
    ["Account"] + M6 + ["Total"],
    ["Income"],
    ["Gross Potential Rent"] + [10000] * 6 + [60000],
    ["Vacancy Loss"] + [-500] * 6 + [-3000],
    ["Laundry Income"] + [200] * 6 + [1200],
    ["Total Income"] + [9700] * 6 + [58200],
    ["Expenses"],
    ["Repairs & Maintenance"] + [1000] * 6 + [6000],
    ["Property Taxes"] + [0] * 5 + [6000, 6000],
    ["Total Operating Expenses", 1000, 1000, 1000, 1000, 1000, 7000, 12000],
    ["Net Operating Income", 8700, 8700, 8700, 8700, 8700, 2700, 46200],
]
# 10 units at 1,000 market rent: 10,000 a month, 120,000 a year. 9 occupied paying 950 = 8,550.
RR = [["Unit", "Market Rent", "Lease Rent", "Status"]] + [[100 + i, 1000, 950, "Occupied"] for i in range(1, 10)] + [[110, 1000, None, "Vacant"]]


def csv(rows: list[list]) -> bytes:
    return "\n".join(",".join("" if c is None else str(c) for c in r) for r in rows).encode()


def six(with_rent_roll: bool = False):
    return process(rent_roll=(csv(RR), "rr.csv") if with_rent_roll else None, t12=(csv(T6), "t6.csv"))


def test_six_months_are_read_and_labeled_t6():
    r = six()
    t = r.t12
    assert (t.n_months, t.period, t.annual, t.partial) == (6, "T-6", "T-6 annualized", True)
    m = t.result.metric
    assert m("Total income (T-6)") == pytest.approx(58200)
    assert m("Total operating expenses (T-6)") == pytest.approx(12000)
    assert m("NOI (T-6)") == pytest.approx(46200)
    assert m("Net rental income (T-6)") == pytest.approx(57000)
    assert m("Total income (T-6 annualized)") == pytest.approx(116400)
    assert m("Total operating expenses (T-6 annualized)") == pytest.approx(24000)
    assert m("NOI (T-6 annualized)") == pytest.approx(92400)
    assert m("Net rental income (T-6 annualized)") == pytest.approx(114000)
    assert m("NOI (T-3 annualized)") == pytest.approx(80400)
    assert m("Expense ratio (T-6)") == pytest.approx(12000 / 58200)
    # Nothing calls six months a T-12.
    assert not [x.name for x in t.result.metrics if "T-12" in x.name]
    # It still ties to the file's own printed totals.
    assert not r.errors
    assert sum("ties to the file's own total" in f.message for f in r.flags) == 3


def test_a_short_statement_is_a_warning_that_says_what_was_done():
    msgs = [f.message for f in six().flags if f.severity == "warning"]
    assert any("6-month statement (Jan 2026 to Jun 2026), not a full T-12" in x and "x 12/6" in x for x in msgs)
    # Taxes paid in one lump: T-3 x 4 = 24,000 vs the six months annualized to 12,000.
    assert any("'Property Taxes': last 3 months x 4 = 24,000, but the 6 months annualize to 12,000" in x for x in msgs)


def test_workbook_labels_the_columns_and_leaves_t12_link_keys_blank():
    report = six(with_rent_roll=True)
    wb = load_workbook(io.BytesIO(to_workbook(report)), data_only=True)
    os_ = wb["Operating Statement"]
    head = [c.value for c in os_[5]]
    assert head[2:8] == M6
    assert head[8:11] == ["T-6", "T-6 annualized (x 12/6)", "T-3 annualized"]
    noi = next(r for r in os_.iter_rows(min_row=6) if r[0].value == "Net operating income")
    assert [noi[8].value, noi[9].value, noi[10].value] == [pytest.approx(46200), pytest.approx(92400), pytest.approx(80400)]
    assert "6 months, not a full T-12" in wb["Summary"]["B7"].value
    summary = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    assert summary["NOI (T-6 annualized)"] == pytest.approx(92400)
    assert summary["NOI per unit (T-6 annualized)"] == pytest.approx(9240)  # 92,400 / 10 units
    assert "NOI (T-12)" not in summary
    # Quick Underwrite works off the annualized column, and says so.
    uw = wb["Quick Underwrite"]
    assert uw["B16"].value == "T-6 annualized"
    assert uw["B23"].value == pytest.approx(92400) and uw["C23"].value == pytest.approx(116400 - 24000)
    # Model Link: a model pointed at t12_noi stays blank rather than showing half a year as a year.
    link = {r[0].value: r[2].value for r in wb["Model Link"].iter_rows(min_row=2)}
    assert link["t12_noi"] is None and link["t12_total_income"] is None and link["t12_gpr"] is None
    assert link["annualized_noi"] == pytest.approx(92400)
    assert link["annualized_total_income"] == pytest.approx(116400)
    assert link["annualized_net_rental_income"] == pytest.approx(114000)
    assert link["statement_months"] == 6
    assert link["t3a_noi"] == pytest.approx(80400)
    vals = link_values(report)  # what "fill my template" writes
    assert vals["t12_noi"] is None and vals["annualized_noi"] == pytest.approx(92400)


def test_reconciliation_compares_the_annualized_gpr():
    r = six(with_rent_roll=True)
    gpr = next(c for c in r.checks if c.name.startswith("Gross potential rent: T-6 annualized vs"))
    assert gpr.rent_roll == pytest.approx(120000) and gpr.t12 == pytest.approx(120000)  # 60,000 x 12/6 vs 10,000 x 12
    assert gpr.result == "ok"  # unannualized it would read -50%


def test_mapped_tab_columns_follow_the_month_count():
    wb = load_workbook(io.BytesIO(to_workbook(six())))
    ws = wb["T-12 (mapped)"]
    head = [c.value for c in ws[1]]
    assert head[4:10] == M6 and head[10:15] == ["T-6 (sum of months)", "File total", "Source row", "Mapped because", "T-6 minus file total"]
    assert ws["K2"].value == "=SUM(E2:J2)"


def test_a_three_month_statement_has_no_duplicate_metrics():
    rows = [["Account"] + M6[3:], ["Income"], ["Gross Potential Rent", 10000, 10000, 10000], ["Expenses"], ["Repairs", 1000, 1000, 1000]]
    t = process(t12=(csv(rows), "t3.csv")).t12
    names = [x.name for x in t.result.metrics]
    assert len(names) == len(set(names))
    assert t.result.metric("NOI (T-3)") == pytest.approx(27000)  # (10,000 - 1,000) x 3
    assert t.result.metric("NOI (T-3 annualized)") == pytest.approx(108000)  # x 12/3


def test_skipped_months_are_a_warning():
    rows = [["Account", "Jan 2026", "Feb 2026", "Apr 2026", "May 2026"], ["Income"], ["Gross Potential Rent", 1, 1, 1, 1], ["Expenses"], ["Repairs", 1, 1, 1, 1]]
    flags = process(t12=(csv(rows), "t.csv")).flags
    assert any(f.severity == "warning" and "skip Mar 2026" in f.message for f in flags)


def test_a_full_t12_is_unchanged():
    rows = [["Account"] + [f"{m} 2026" for m in ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")],
            ["Income"], ["Gross Potential Rent"] + [1000] * 12, ["Expenses"], ["Repairs"] + [100] * 12]
    r = process(t12=(csv(rows), "t12.csv"))
    assert r.t12.period == "T-12" and not r.t12.partial
    assert r.t12.result.metric("NOI (T-12)") == pytest.approx(10800)
    assert not any("not a full T-12" in f.message for f in r.flags)


@needs_lo
def test_every_formula_recalculates_on_a_six_month_statement():
    book = build(six(with_rent_roll=True))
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
    assert not wrong, wrong[:10]


def test_offer_on_a_six_month_statement_starts_from_t6_annualized(tmp_path, capsys):
    # Going-in cap 6% on NOI (T-6 annualized) 92,400 (worked out at the top): 92,400 / 0.06 = 1,540,000.
    # Year 1 NOI with no growth typed is the same 92,400, and the screen says the start is a short statement.
    from oyu import cli
    (tmp_path / "t6.csv").write_bytes(csv(T6))
    assert cli.main(["--export-inputs", str(tmp_path / "in.csv")]) == 0
    (tmp_path / "in.csv").write_text((tmp_path / "in.csv").read_text().replace("t_cap,,", "t_cap,6%,"))
    capsys.readouterr()
    assert cli.main(["--t12", str(tmp_path / "t6.csv"), "--inputs", str(tmp_path / "in.csv"), "--out", str(tmp_path / "o.xlsx")]) == 0
    out = capsys.readouterr().out
    assert "Offer: $1,540,000" in out and "Set by: Going-in cap rate" in out
    assert "shorter than 12 months" in out and "T-6 annualized" in out
    ws = load_workbook(tmp_path / "o.xlsx", data_only=True)["Offer Price"]
    rows = {r[0]: r[1:] for r in ws.iter_rows(values_only=True) if r[0]}
    assert rows["Max offer that hits every target"][0] == 1_540_000
    assert rows["Net operating income"][1] == 92_400
    assert any("6 months, not a full T-12" in str(k) for k in rows)
