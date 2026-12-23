"""The offer: a price solved from return targets, the 10-year forecast behind it, and the workbook with the inputs typed in.

Expected numbers are worked by hand from samples/expected.json, never copied from the code. The random test compares
three independent calculations: the engine (oyu/forecast.py), the workbook's formulas through oyu/calc.py, and the
same formulas in LibreOffice with every stored result removed first."""

from __future__ import annotations

import io
import json
import random
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from oyu import calc, cli
from oyu.forecast import InputError, clean_inputs, irr, lease_loss, max_offer, project, returns_at, solve
from oyu.offer import DoesNotTie, STARTER, STARTER_SOURCE, deal_from, inputs_csv, items, load_inputs, ranges, run, start, to_offer_workbook
from oyu.pipeline import process, to_workbook
from oyu.web import app, render_page
from test_market import fetch
from test_workbook import EXPECTED, FIX, ROOT, SAMPLES, _file, larkspur, needs_lo, recalculated

NOI = EXPECTED["t12"]["noi"]
TAXES = EXPECTED["t12"]["categories"]["taxes"]
GPR = EXPECTED["t12"]["categories"]["gpr"]
W = SAMPLES / "wrenfield-commons"
CENT = 0.01


@pytest.fixture(scope="module")
def report():
    return larkspur()


@pytest.fixture(scope="module")
def deal(report):
    return deal_from(report)


@pytest.fixture(scope="module")
def wrenfield():
    f = lambda n: _file(W / f"wrenfield-commons-{n}")  # noqa: E731
    return process(rent_roll=f("rent-roll.xlsx"), t12=f("t12.xlsx"), om=f("om.pdf"))


def offer(deal, **inp):
    return max_offer(deal, clean_inputs(inp, tuple(deal["expenses"])))


# ---------- the price, by hand ----------

def test_starting_numbers_are_the_files_own(deal):
    assert sum(deal["income"].values()) - sum(deal["expenses"].values()) == pytest.approx(NOI)
    assert deal["units"] == EXPECTED["rent_roll"]["total_units"]
    assert deal["market_rent_monthly"] == EXPECTED["rent_roll"]["market_rent_monthly"]
    assert deal["lease_count"] == EXPECTED["rent_roll"]["occupied"]


def test_going_in_cap_target_is_noi_over_cap(deal):
    assert offer(deal, t_cap=0.06) == pytest.approx(NOI / 0.06, abs=CENT)


def test_taxes_that_follow_the_price_are_solved_not_iterated(deal):
    # price x cap = NOI + old taxes - price x ratio x millage / 1000
    assert offer(deal, t_cap=0.06, assess_ratio=0.8, millage=20) == pytest.approx((NOI + TAXES) / (0.06 + 0.016), abs=CENT)


def test_unlevered_irr_one_year_hold(deal):
    # flat: price x (1 + closing) x (1 + r) = NOI + NOI / cap x (1 - selling costs)
    want = (NOI + NOI / 0.055 * 0.98) / (1.01 * 1.09)
    assert offer(deal, t_unlev_irr=0.09, exit_cap=0.055, hold=1, closing_pct=0.01, sell_costs=0.02) == pytest.approx(want, abs=CENT)


def test_levered_irr_with_a_loan_sized_on_the_price(deal):
    # equity 35%, interest-only: (0.35 P)(1 + r) = NOI + NOI / cap - 0.65 P x (1 + rate)
    want = (NOI + NOI / 0.055) / (0.35 * 1.15 + 0.65 * 1.06)
    assert offer(deal, t_lev_irr=0.15, exit_cap=0.055, hold=1, max_ltv=0.65, rate=0.06) == pytest.approx(want, abs=CENT)


def test_levered_irr_with_a_typed_loan(deal):
    # (P - L)(1 + r) = NOI + NOI / cap - L (1 + rate)
    want = (NOI + NOI / 0.055 - 4e6 * 1.06) / 1.15 + 4e6
    assert offer(deal, t_lev_irr=0.15, exit_cap=0.055, hold=1, loan=4e6, rate=0.06) == pytest.approx(want, abs=CENT)


def test_lowest_target_sets_the_offer(deal):
    s = solve(clean_inputs({"t_cap": 0.06, "t_unlev_irr": 0.05, "exit_cap": 0.06, "hold": 1}), project(deal, clean_inputs({"exit_cap": 0.06, "hold": 1})))
    assert s["binding"] == "t_cap" and s["offer"] == pytest.approx(NOI / 0.06, abs=CENT)
    assert next(r for r in s["rows"] if r["key"] == "t_unlev_irr")["price"] == pytest.approx((NOI + NOI / 0.06) / 1.05, abs=CENT)


def test_a_target_that_is_not_ready_means_no_offer(deal):
    o = run(deal, {"t_cap": 0.06, "t_lev_irr": 0.15}, full=False)
    assert o["offer"] is None and [t["why"] for t in o["targets"] if not t["price"]] == ["Needs an exit cap rate"]
    o = run(deal, {"t_lev_irr": 0.15, "exit_cap": 0.055, "max_ltv": 0.65}, full=False)
    assert o["offer"] is None and o["targets"][0]["why"] == "Needs an interest rate"  # never free money
    o = run(deal, {"t_lev_irr": 0.15, "exit_cap": 0.055, "loan": 4e6, "spread": 0.02, "index": [0.04]}, full=False)
    assert o["offer"] is None  # years 2-5 have no rate
    assert run(deal, {}, full=False)["offer"] is None


@pytest.mark.parametrize("seed", range(12))
def test_the_offer_is_the_most_you_can_pay(deal, seed):
    """At the offer every target is met; $1,000 more misses at least one."""
    inp = clean_inputs(some_inputs(seed), tuple(deal["expenses"]))
    p = project(deal, inp)
    s = solve(inp, p)
    if s["offer"] is None:
        return
    gets = {"t_lev_irr": "lev_irr_used", "t_em": "em", "t_unlev_irr": "unlev_irr_used", "t_coc1": "coc1", "t_avg_coc": "avg_coc", "t_cap": "cap", "t_yoc": "yoc"}

    def met(price):
        r = returns_at(deal, inp, p, price)
        return [r[gets[t["key"]]] is not None and r[gets[t["key"]]] >= t["target"] - 1e-9 for t in s["rows"]]

    assert all(met(s["offer"] - 1)) and not all(met(s["offer"] + 1000))


# ---------- the forecast, by hand ----------

def test_leases_roll_to_market_one_at_a_time():
    deal = {"market_rent_monthly": 1000.0, "leases": [[6, 900.0, 1000.0, False]]}
    flat = lease_loss(deal, [1.0] * 11)
    assert flat[0] == pytest.approx(6 * 100 / 12000) and flat[1:] == [0.0] * 10
    grown = lease_loss(deal, [1.0] + [1.1] * 10)  # signed at 1,000 in month 7, so months 13-18 are 100 under 1,100
    assert grown[1] == pytest.approx(6 * 100 / 13200) and grown[2] == pytest.approx(0)
    kept = lease_loss({**deal, "leases": [[6, 900.0, 1000.0, True]]}, [1.0] * 11)
    assert kept == [pytest.approx(0.1)] * 11  # a subsidized rent doesn't jump to market


def test_growth_and_losses_by_year(deal):
    p = project(deal, clean_inputs({"income_growth": 0.03, "expense_growth": 0.02, "vacancy": [0.08, 0.05], "gpr_mode": "rent_roll"}))
    gpr = EXPECTED["rent_roll"]["market_rent_monthly"] * 12
    assert p.lines["gpr"][0] == pytest.approx(gpr) and p.lines["gpr"][10] == pytest.approx(gpr * 1.03**10)
    assert p.lines["vacancy"][:3] == [pytest.approx(-0.08 * gpr), pytest.approx(-0.05 * gpr * 1.03), pytest.approx(-0.05 * gpr * 1.03**2)]
    assert p.lines["taxes"][4] == pytest.approx(TAXES * 1.02**4)
    assert project(deal, {}).noi == [pytest.approx(NOI)] * 11


def test_amortizing_loan_matches_the_payment_formula(deal):
    r = returns_at(deal, {"loan": 5e6, "rate": 0.06, "amort": 30, "exit_cap": 0.055}, project(deal, {"loan": 5e6, "rate": 0.06, "amort": 30, "exit_cap": 0.055}), 8e6)
    pay = 5e6 * 0.005 / (1 - 1.005**-360)
    assert r["debt_service"][0] == pytest.approx(12 * pay)
    assert r["balance"][4] == pytest.approx(5e6 * 1.005**60 - pay * (1.005**60 - 1) / 0.005)


def test_irr_known_answers():
    assert irr([-100, 10, 110]) == pytest.approx(0.10)
    assert irr([-100, 0, 0, 0]) is None and irr([10, 10]) is None
    assert irr([-100, 40]) == pytest.approx(-0.6)


# ---------- capital spending: when it's funded and who pays ----------

K, SALE = 100_000, NOI / 0.055  # one-year hold, no loan: everything can be done on paper
ONE = {"exit_cap": 0.055, "hold": 1, "capex": [K]}


def at_price(deal, price, **inp):
    i = clean_inputs(inp, tuple(deal["expenses"]))
    return returns_at(deal, i, project(deal, i), price, months=True)


def test_who_pays_changes_the_multiple_not_the_irr(deal):
    cash, equity = at_price(deal, 8e6, **ONE), at_price(deal, 8e6, **ONE, capex_equity=1)
    assert cash["lev_irr"] == pytest.approx((NOI - K + SALE) / 8e6 - 1) and equity["lev_irr"] == pytest.approx(cash["lev_irr"])
    assert cash["em"] == pytest.approx((NOI - K + SALE) / 8e6) and equity["em"] == pytest.approx((NOI + SALE) / (8e6 + K))
    assert cash["coc1"] == pytest.approx((NOI - K) / 8e6) and equity["coc1"] == pytest.approx(NOI / (8e6 + K))
    assert equity["equity_called"] == K and cash["equity_called"] == 0


def test_money_set_aside_at_closing_is_equity_on_day_one(deal):
    r = at_price(deal, 8e6, **ONE, capex_upfront=1)
    assert r["equity"] == pytest.approx(8e6 + K) and r["lev_irr"] == pytest.approx((NOI + SALE) / (8e6 + K) - 1)
    half = at_price(deal, 8e6, **ONE, capex_upfront=0.5, capex_equity=0.5)  # 50,000 at closing, 25,000 new equity, 25,000 cash flow
    assert (half["equity"], half["equity_called"]) == (pytest.approx(8e6 + 50_000), pytest.approx(25_000))
    assert half["cash_after_debt"][0] == pytest.approx(NOI - 25_000) and half["months"]["set_aside"][5] == pytest.approx(25_000)
    assert half["yoc"] == pytest.approx(NOI / (8e6 + K)) == at_price(deal, 8e6, **ONE)["yoc"]  # the work costs the same either way


def test_the_offer_follows_the_funding(deal):
    assert offer(deal, t_em=1.1, **ONE) == pytest.approx((NOI - K + SALE) / 1.1, abs=CENT)
    assert offer(deal, t_em=1.1, **ONE, capex_equity=1) == pytest.approx((NOI + SALE) / 1.1 - K, abs=CENT)
    assert offer(deal, t_coc1=0.05, **ONE, capex_equity=1) == pytest.approx(NOI / 0.05 - K, abs=CENT)
    assert offer(deal, t_lev_irr=0.1, **ONE, capex_upfront=1) == pytest.approx((NOI + SALE) / 1.1 - K, abs=CENT)


def test_capital_spending_after_the_sale_is_never_funded(deal):
    r = at_price(deal, 8e6, exit_cap=0.055, hold=1, capex=[K, 5e6], capex_upfront=1)
    assert r["equity"] == pytest.approx(8e6 + K)


# ---------- by month ----------

def test_monthly_irr_target_by_hand(deal):
    # price = 12 level months of NOI and the sale in month 12, each discounted at the monthly rate behind 12% a year
    d = 1.12 ** (1 / 12)
    want = sum(NOI / 12 / d**m for m in range(1, 13)) + SALE / 1.12
    got = offer(deal, t_lev_irr=0.12, exit_cap=0.055, hold=1, irr_basis="monthly")
    assert got == pytest.approx(want, abs=CENT) and got > offer(deal, t_lev_irr=0.12, exit_cap=0.055, hold=1)
    assert at_price(deal, want, exit_cap=0.055, hold=1)["lev_irr_monthly"] == pytest.approx(0.12)


@pytest.mark.parametrize("seed", range(12))
def test_every_twelve_months_add_up_to_the_year(deal, seed):
    inp = clean_inputs(some_inputs(seed), tuple(deal["expenses"]))
    r = returns_at(deal, inp, project(deal, inp), 8e6, months=True)
    m, H = r["months"], r["hold"]
    for y in range(H):
        s = slice(12 * y, 12 * y + 12)
        assert sum(m["noi"][s]) == pytest.approx(r["noi"][y]) and sum(m["after"][s]) == pytest.approx(r["cash_after_debt"][y])
        assert sum(m["levered"][12 * y + 1:12 * y + 13]) == pytest.approx(r["levered"][y + 1]) and m["balance"][12 * y + 11] == pytest.approx(r["balance"][y], abs=0.01)


def test_months_follow_the_leases_and_the_renovations(deal):
    flat = {**deal, "market_rent_monthly": 1000.0, "leases": [[6, 900.0, 1000.0, False]], "income": {**deal["income"], "gpr": 12000.0}}
    i = clean_inputs({"ltl_mode": "leases", "exit_cap": 0.05, "reno_units": [2], "reno_premium": 50, "reno_months": 3, "mgmt_pct": 0}, tuple(deal["expenses"]))
    inc = returns_at(flat, i, project(flat, i), 1e6, months=True)["months"]["income"]
    assert inc[6] - inc[5] == pytest.approx(100)  # the lease resets to market in month 7
    assert inc[9] - inc[8] == pytest.approx(100)  # 2 units x $50 start in month 10: the last 3 months of the year


def test_months_that_fall_short_are_counted_and_said(deal):
    m = at_price(deal, 8e6, exit_cap=0.055, hold=2, capex=[NOI + 12_000])["months"]["short"]
    assert (m["months"], m["first"]) == (12, 1) and m["total"] == pytest.approx(12_000) and m["worst"] == pytest.approx(1_000)
    say = lambda **i: " ".join(c["text"] for c in run(deal, {"exit_cap": 0.055, "capex": [NOI + 12_000], **i}, price=8e6)["checks"])  # noqa: E731
    assert "falls short in 12 months, $12,000 in all" in say() and "falls short" not in say(capex_equity=1) and "falls short" not in say(capex_upfront=1)


# ---------- the loan ----------

def test_interest_only_none_some_and_all(deal):
    loan = {"loan": 5e6, "rate": 0.06, "exit_cap": 0.055, "hold": 5}
    pay = 12 * 5e6 * 0.005 / (1 - 1.005**-360)
    assert at_price(deal, 8e6, **loan, amort=30)["debt_service"][:5] == [pytest.approx(pay)] * 5
    some = at_price(deal, 8e6, **loan, amort=30, io_years=2)["debt_service"]
    assert some[:5] == [pytest.approx(300_000)] * 2 + [pytest.approx(pay)] * 3  # the 30-year schedule starts when the interest-only years end
    assert at_price(deal, 8e6, **loan)["debt_service"][:5] == [pytest.approx(300_000)] * 5
    v = run(deal, {**loan, "amort": 30, "io_years": 2}, price=8e6)["payment_versions"]
    assert [x["yours"] for x in v] == [False, True, False] and v[2]["balance"] == pytest.approx(5e6) and v[0]["balance"] < v[1]["balance"] < 5e6


def test_floating_rate_is_capped_and_a_missing_index_is_said(deal):
    i = {"loan": 5e6, "rate": 0.06, "exit_cap": 0.055, "hold": 3, "spread": 0.02, "index": [0.03, 0.05], "cap_strike": 0.04}
    assert at_price(deal, 8e6, **i)["debt_service"][:3] == [pytest.approx(250_000), pytest.approx(300_000), pytest.approx(300_000)]
    text = " ".join(c["text"] for c in run(deal, i, price=8e6)["checks"])
    assert "no index is typed for year 3. Those years use the 6.00% rate" in text
    assert "no rate cap" in " ".join(c["text"] for c in run(deal, {**i, "index": [0.03] * 3, "cap_strike": None}, price=8e6)["checks"])


def test_funding_ways_side_by_side(deal):
    v = run(deal, {**ONE, "t_em": 1.1, "capex_upfront": 0.5}, price=8e6)["funding_versions"]
    assert [x["yours"] for x in v] == [False, False, False, True]
    assert v[0]["em"] == pytest.approx((NOI - K + SALE) / 8e6) and v[1]["offer"] == pytest.approx((NOI + SALE) / 1.1 - K, abs=CENT)
    assert v[0]["lev_irr_used"] == pytest.approx(v[1]["lev_irr_used"]) and v[2]["equity"] == pytest.approx(8e6 + K)
    assert run(deal, {"t_cap": 0.06})["funding_versions"] is None


# ---------- what moves it ----------

def test_believe_rows_really_reach_the_price(deal):
    inp = {"t_unlev_irr": 0.08, "exit_cap": 0.06, "income_growth": 0.02, "expense_growth": 0.02}
    o = run(deal, inp, price=9_500_000)
    rows = {r["key"]: r["needs"] for r in o["believe"]["rows"]}
    assert o["offer"] < 9_500_000 and rows["exit_cap"] < 0.06 and rows["income_growth"] > 0.02
    assert offer(deal, **{**inp, "exit_cap": round(rows["exit_cap"], 9)}) == pytest.approx(9_500_000, abs=50)
    assert offer(deal, **{**inp, "income_growth": round(rows["income_growth"], 9)}) == pytest.approx(9_500_000, abs=50)
    assert o["grid"]["rows"][2]["offers"][2] == pytest.approx(o["offer"]) and o["holds"][4]["offer"] == pytest.approx(o["offer"])
    up = next(m for m in o["movers"] if m["key"] == "exit_cap")
    assert up["up"] == pytest.approx(offer(deal, **{**inp, "exit_cap": 0.0625}) - o["offer"])


def test_range_test_is_repeatable_and_says_what_the_ranges_imply(deal):
    inp = {"t_cap": 0.06, "t_unlev_irr": 0.08, "exit_cap": 0.06, "income_growth": 0.02}
    a = ranges(deal, inp, {"exit_cap": [0.055, 0.065]})
    assert a == ranges(deal, inp, {"exit_cap": [0.055, 0.065]})
    assert a["price_for"]["90"] <= a["price_for"]["75"] <= a["price_for"]["50"]
    flat = ranges(deal, inp, {"exit_cap": [0.06, 0.06]})
    assert flat["chance_at_offer"] == 1.0 and flat["offers"]["p10"] == pytest.approx(flat["offers"]["p90"])
    with pytest.raises(InputError, match="inside its range"):
        ranges(deal, inp, {"exit_cap": [0.061, 0.065]})
    with pytest.raises(InputError, match="at least one driver"):
        ranges(deal, inp, {})


def test_checks_say_what_a_careful_reader_would_ask(deal):
    text = " ".join(c["text"] for c in run(deal, {"t_cap": 0.06, "exit_cap": 0.05}, full=False)["checks"])
    for words in ("Taxes are the seller's", "Insurance is the T-12's", "No replacement reserves", "exit cap (5.00%) is below the going-in cap"):
        assert words in text
    quiet = " ".join(c["text"] for c in run(deal, {"t_cap": 0.06, "exit_cap": 0.065, "taxes": 130000, "insurance": 41250, "reserves": 250}, full=False)["checks"])
    for words in ("Taxes are", "Insurance is", "No replacement", "exit cap ("):
        assert words not in quiet
    big = run(deal, {"t_cap": 0.06, "min_dy": 0.05, "rate": 0.05}, full=False)["checks"]
    assert any(c["level"] == "stop" and "bigger than the price" in c["text"] for c in big)


# ---------- inputs ----------

@pytest.mark.parametrize("bad,words", [({"exit_cap": 5.5}, "missing % sign"), ({"hold": 2.5}, "whole number"), ({"io_years": 1.5}, "whole number"), ({"capex_equity": 60}, "missing % sign"), ({"irr_basis": "daily"}, "one of"), ({"loan": -1}, "can't be negative"),
                                       ({"nope": 1}, "Unknown input"), ({"rate": "6%"}, "isn't a number"), ({"growth.pool": 0.02}, "Unknown input"),
                                       ({"vacancy": 0.05}, "list"), ({"gpr_mode": "guess"}, "one of")])
def test_typos_are_refused_not_underwritten(deal, bad, words):
    with pytest.raises(InputError, match=words):
        clean_inputs(bad, tuple(deal["expenses"]))


def test_every_input_has_a_cell_and_the_file_round_trips(report):
    wb = load_workbook(io.BytesIO(to_workbook(report)))
    for i in items().values():
        assert i.sheet in wb.sheetnames, i.key
        assert wb[i.sheet][i.cell].fill.fgColor.rgb not in ("00000000", None), f"{i.key} -> {i.sheet} {i.cell} isn't an input cell"
    inp = {**STARTER, "vacancy": [0.05, None, 0.04] + [None] * 8, "growth.taxes": 0.05, "price": 8e6}
    assert load_inputs(inputs_csv(inp)) == inp
    assert load_inputs("key,value\nexit_cap,5.5%\nloan,\"$5,000,000\"\nhold,\n") == {"exit_cap": 0.055, "loan": 5e6}
    with pytest.raises(ValueError, match="isn't a number"):
        load_inputs("key,value\nexit_cap,five\n")


def test_documents_and_market_data_suggest_but_never_fill():
    docs = [(*_file(FIX / "intake" / f"larkspur-{n}.pdf"), k) for n, k in (("tax-bill", "tax"), ("insurance-quote", "insurance"), ("loan-quote", "loan"))]
    want = json.loads((FIX / "intake" / "expected.json").read_text())
    mk, _ = fetch()
    rep = process(rent_roll=_file(SAMPLES / "larkspur-flats-rent-roll.xlsx"), t12=_file(SAMPLES / "larkspur-flats-t12.xlsx"), docs=docs, market=mk,
                  market_file=_file(FIX / "market" / "riverbend-market-quarterly.csv"))
    s = start(rep)
    got = {}
    for x in s["suggestions"]:
        if x["use"]:
            got.setdefault(x["key"], x)
    loan, tax = want["larkspur-loan-quote.pdf"], want["larkspur-tax-bill.pdf"]
    assert got["rate"]["value"] == loan["rate"] and got["max_ltv"]["value"] == loan["max_ltv"] and got["min_dy"]["value"] == loan["min_debt_yield"]
    assert got["insurance"]["value"] == want["larkspur-insurance-quote.pdf"]["premium"]
    assert got["millage"]["value"] == tax["millage"] and got["assess_ratio"]["value"] == pytest.approx(tax["assessed_value"] / tax["market_value"])
    assert all("p1" in got[k]["source"] for k in ("rate", "insurance", "millage"))
    treasury = [x for x in s["suggestions"] if "Treasury" in x["source"]]
    assert treasury and not any(x["use"] for x in treasury)  # a Treasury yield is context, not your loan's rate
    assert s["market"]["facts"] and all(f["source"] and f["when"] for f in s["market"]["facts"])
    assert run(s["deal"], {})["offer"] is None  # nothing was typed for you
    # a used suggestion keeps its source in the workbook
    data = to_offer_workbook(rep, {"t_cap": 0.06, "insurance": got["insurance"]["value"]}, None, {"insurance": got["insurance"]["source"]})
    log = [r for r in load_workbook(io.BytesIO(data))["Inputs Log"].iter_rows(min_row=7, values_only=True)]
    assert any(r[1] == 41250 and "larkspur-insurance-quote.pdf" in r[3] for r in log)


# ---------- the workbook ----------

def some_inputs(seed: int) -> dict:
    """A random but sensible set of inputs, using most of what the screen offers."""
    rnd = random.Random(seed)
    u = lambda a, b: round(rnd.uniform(a, b), 4)  # noqa: E731
    i = {"income_growth": u(0, .04), "expense_growth": u(.01, .04), "exit_cap": u(.045, .07), "hold": rnd.randint(1, 10), "rate": u(.045, .075),
         "amort": rnd.choice([0, 25, 30]), "sell_costs": u(0, .03), "closing_pct": u(0, .02), "reserves": rnd.choice([0, 250]), "t_lev_irr": u(.09, .16)}
    if seed % 2:
        i |= {"max_ltv": u(.5, .7), "min_dscr": 1.25, "loan_fee": .01, "io_years": rnd.randint(0, 3), "assess_ratio": .85, "millage": 21.5}
    else:
        i |= {"loan": 4.5e6, "taxes": 125000, "insurance": 41250, "closing": 60000}
    if seed % 3 == 0:
        i |= {"reno_units": [8, 8, 4], "reno_cost": 9000, "reno_premium": 110, "reno_months": 6, "capex": [50000, None, 25000], "t_em": 1.6, "gpr_mode": "rent_roll", "ltl_mode": "leases"}
    if seed % 4 == 1:
        i |= {"spread": .025, "index": [.04, .038, .036] + [.035] * 7, "cap_strike": .0375, "lp_share": .9, "pref": .08, "promote": .2, "hurdle2": .14, "promote2": .3}
    if seed % 4 == 2:
        i |= {"refi_year": 3, "refi_loan": 5e6, "refi_rate": .055, "refi_amort": 30, "refi_cost": .01, "vacancy": [.09, .07, None, .05], "t_coc1": .04, "t_avg_coc": .05}
    if seed % 5 == 4:
        i |= {"rent_growth": [.05, None, .02], "other_growth": [.01], "growth.payroll": .045, "mgmt_pct": .03, "t_cap": .05, "t_yoc": .055, "yoc_year": min(3, i["hold"])}
    if seed % 3 == 0:  # capital spending set aside at closing, paid with equity, or from cash flow, in every mix
        i |= {"capex_upfront": [0, .4, 1][seed // 3 % 3], "capex_equity": [1, .5, 0][seed // 6 % 3], "t_coc1": .02}
    if seed % 2 == 0:
        i |= {"irr_basis": "monthly", "t_unlev_irr": .07}
    return i


@pytest.mark.parametrize("seed", range(12))
def test_engine_and_workbook_formulas_agree(report, seed):
    to_offer_workbook(report, some_inputs(seed), None if seed % 3 else 7.5e6)  # raises DoesNotTie if they don't


def test_a_disagreement_stops_the_download(report, monkeypatch):
    monkeypatch.setattr("oyu.offer.returns_at", lambda *a, **k: {**returns_at(*a, **k), "sale_price": 1.0})
    with pytest.raises(DoesNotTie, match="sale price"):
        to_offer_workbook(report, some_inputs(1))


@needs_lo
@pytest.mark.parametrize("seed", [0, 1, 6, 9])
def test_stored_results_match_libreoffice(report, seed):
    data = to_offer_workbook(report, some_inputs(seed))
    ours, formulas = load_workbook(io.BytesIO(data), data_only=True), load_workbook(io.BytesIO(data))
    buf = io.BytesIO()
    load_workbook(io.BytesIO(data)).save(buf)  # drops every stored result, so LibreOffice has to calculate
    theirs = recalculated(buf.getvalue())
    n = 0
    for ws in formulas:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type != "f":
                    continue
                a, b = (w[ws.title][c.coordinate].value for w in (ours, theirs))
                if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                    assert a == pytest.approx(b, rel=1e-6, abs=1e-6), f"{ws.title}!{c.coordinate}"
                else:
                    assert (a or None) == (b or None), f"{ws.title}!{c.coordinate}: {c.value}"
                n += 1
    assert n > 1500 and isinstance(ours["Offer Price"]["B17"].value, (int, float))


def test_plain_workbook_has_the_tab_blank_and_ready(report):
    wb = load_workbook(io.BytesIO(to_workbook(report)), data_only=True)
    assert wb.sheetnames.index("Offer Price") == wb.sheetnames.index("Deal Summary") + 1 and "Inputs Log" not in wb.sheetnames
    assert wb["Offer Price"]["B17"].value in (None, "")  # no target typed, no offer


def test_placeholders_are_marked_in_the_workbook_memo_and_deck(report):
    from oyu.report import build_memo, load_model, offer_figs, to_markdown

    data = to_offer_workbook(report, STARTER, None, {k: STARTER_SOURCE for k, v in STARTER.items() if not isinstance(v, str)})
    m = load_model(data, "x.xlsx", recalc=False)
    figs, table, warn = offer_figs(m)
    n = sum(not isinstance(v, str) for v in STARTER.values())
    assert figs[0].value > 0 and len(table.rows) == 1 and warn.startswith(f"{n} input(s)")
    assert "## Offer price" in to_markdown(build_memo(m)) and warn in to_markdown(build_memo(m))
    assert offer_figs(load_model(to_workbook(report), "y.xlsx", recalc=False)) == ([], None, "")


def test_calculator_refuses_what_it_does_not_know(report):
    from oyu.workbook import build

    book = build(report)
    book.wb["Pro Forma"]["B6"] = 0.03
    book.wb["Pro Forma"]["Z1"] = "=XLOOKUP(B6,B6:B7,B6:B7)"
    with pytest.raises(calc.Unsupported, match="XLOOKUP"):
        calc.Calc(book).recalc({("Pro Forma", "B6")})


# ---------- the app and the command line ----------

def _files():
    return {"rent_roll": ("rr.xlsx", (W / "wrenfield-commons-rent-roll.xlsx").read_bytes()), "t12": ("t12.xlsx", (W / "wrenfield-commons-t12.xlsx").read_bytes()),
            "om": ("om.pdf", (W / "wrenfield-commons-om.pdf").read_bytes())}


def test_web_start_run_ranges_export(wrenfield):
    c = TestClient(app)
    s = c.post("/api/offer/start", files=_files()).json()
    assert s["deal"]["ask"]["value"] == 45_000_000 and s["deal"]["units"] == 216  # ANSWER_KEY.md
    inp = s["starter"]["inputs"]
    o = c.post("/api/offer/run", json={"deal": s["deal"], "inputs": inp}).json()
    assert o["offer"] == pytest.approx(run(deal_from(wrenfield), inp)["offer"]) and o["ask_returns"]["lev_irr"] < inp["t_lev_irr"]
    r = c.post("/api/offer/ranges", json={"deal": s["deal"], "inputs": inp, "ranges": {"exit_cap": [0.05, 0.06]}, "price": o["rounded"]}).json()
    assert 0 < r["chance"] < 1
    x = c.post("/api/offer/export", files=_files(), data={"kind": "xlsx", "inputs": json.dumps(inp)})
    wb = load_workbook(io.BytesIO(x.content), data_only=True)
    assert wb["Quick Underwrite"]["B6"].value == o["rounded"] and wb["Offer Price"]["B17"].value == pytest.approx(o["offer"], abs=1)
    assert "Wrenfield" in x.headers["content-disposition"]
    for kind, magic in (("memo", b"PK"), ("deck", b"PK"), ("md", b"#")):
        assert c.post("/api/offer/export", files=_files(), data={"kind": kind, "inputs": json.dumps(inp)}).content.startswith(magic)
    assert load_inputs(c.post("/api/offer/inputs", json={"deal": s["deal"], "inputs": inp}).content) == inp


def test_web_refuses_bad_requests_in_plain_words():
    c = TestClient(app)
    rr_only = {"rent_roll": _files()["rent_roll"]}
    assert "needs a T-12" in c.post("/api/offer/start", files=rr_only).json()["detail"]
    s = c.post("/api/offer/start", files=_files()).json()
    for body, words in (({"deal": s["deal"], "inputs": {"exit_cap": 5.5}}, "missing % sign"), ({"deal": {}, "inputs": {}}, "Build my offer again"),
                        ({"deal": s["deal"], "inputs": {}, "price": -5}, "above zero"), ([1], "didn't come through")):
        r = c.post("/api/offer/run", json=body)
        assert r.status_code == 422 and words in r.json()["detail"], body
    assert c.post("/api/offer/run", content=b"not json").status_code == 422
    assert c.post("/api/offer/export", files=_files(), data={"kind": "save"}, headers={"X-OYU-Deals": "1"}).status_code == 404  # no workspace: nothing to save to


def test_export_can_save_to_the_workspace(tmp_path, monkeypatch):
    monkeypatch.setenv("OYU_WORKSPACE", str(tmp_path))
    c = TestClient(app, base_url="http://127.0.0.1", client=("127.0.0.1", 50000))
    d = {"kind": "save", "inputs": json.dumps(STARTER)}
    assert c.post("/api/offer/export", files=_files(), data=d).status_code == 403  # another site can't post here
    r = c.post("/api/offer/export", files=_files(), data=d, headers={"X-OYU-Deals": "1"})
    assert r.status_code == 200 and r.json()["name"].startswith("Wrenfield")


def test_offer_screen_is_self_host_only():
    page, hosted = render_page(), render_page(scrub=False, scans=False)  # the second is how the hosted app draws its page
    assert 'id="offer-btn"' in page and "{offer" not in page and "{review_cls" not in page
    assert "offer-btn" not in hosted and "/api/offer" not in hosted and "{offer" not in hosted and "{review_cls" not in hosted


def test_command_line(tmp_path, capsys):
    assert cli.main(["--export-inputs", str(tmp_path / "in.csv")]) == 0
    text = (tmp_path / "in.csv").read_text().replace("t_cap,,", "t_cap,6%,")
    (tmp_path / "in.csv").write_text(text)
    rc = cli.main([str(SAMPLES / "larkspur-flats-rent-roll.xlsx"), str(SAMPLES / "larkspur-flats-t12.xlsx"), "--inputs", str(tmp_path / "in.csv"), "--out", str(tmp_path / "o.xlsx")])
    out = capsys.readouterr().out
    assert rc == 0 and f"Offer: ${int(NOI / 0.06 / 1000) * 1000:,.0f}" in out and "Set by: Going-in cap rate" in out
    assert load_workbook(tmp_path / "o.xlsx", data_only=True)["Quick Underwrite"]["B6"].value == int(NOI / 0.06 / 1000) * 1000
    (tmp_path / "in.csv").write_text("key,value\nexit_cap,5.5\n")
    assert cli.main([str(SAMPLES / "larkspur-flats-t12.xlsx"), "--inputs", str(tmp_path / "in.csv"), "--out", str(tmp_path / "p.xlsx")]) == 2
    assert not (tmp_path / "p.xlsx").exists()


def test_the_screen_shows_census_rents_and_incomes():
    """The page promises the Census figures; they were fetched and then left off the offer screen's table."""
    a = json.loads((ROOT / "tests" / "fixtures" / "market" / "expected.json").read_text())["acs"]
    mk, _ = fetch()
    m = start(process(*(_file(SAMPLES / f"larkspur-flats-{x}.xlsx") for x in ("rent-roll", "t12")), market=mk))["market"]
    now = {x["label"]: x for x in m["facts"] if x["when"] == a["vintage"] and "County" in x["where"] and "Tract" not in x["where"]}
    assert now["Median gross rent ($ per month)"]["text"] == f"${a['rent']:,}"
    assert now["Median household income ($)"]["text"] == f"${a['income']:,}"
    assert now["Population"]["text"] == f"{a['pop']:,}"
    assert "Median" in m["facts"][0]["label"] and all(x["source"] and x["where"] for x in m["facts"])
    # the tract's income is one Census doesn't publish: listed as not found, never shown as a number
    assert not any("income" in x["label"] and "Tract" in x["where"] for x in m["facts"])
    assert any("income" in x["what"] and "Tract" in x["what"] for x in m["missing"])


def test_the_choices_on_the_screen_reach_every_debt_and_capital_input():
    """Those two groups are laid out by hand (fixed or floating, I/O, who pays), so nothing may be left off the page."""
    from oyu.offer import GROUPS
    from oyu.offer_page import OFFER_JS

    drawn = OFFER_JS.split("function debtNodes")[1].split("const drawHints")[0]
    for title, _, its in GROUPS:
        if title in ("Debt", "Renovations and capital"):
            assert [i.key for i in its if f"'{i.key}'" not in drawn] == [], title


def test_monthly_tab_ties_and_reaches_the_memo(report):
    from oyu.report import build_memo, load_model, to_markdown

    data = to_offer_workbook(report, {**STARTER, "irr_basis": "monthly", "capex": [K], "capex_upfront": 0.4, "capex_equity": 1.0})
    wb = load_workbook(io.BytesIO(data), data_only=True)
    m, d = wb["Monthly Cash Flow"], {r[0].value: r[1].value for r in wb["Deal Summary"].iter_rows(max_col=2) if r[0].value}
    assert m["B20"].value == "OK" and wb["Offer Price"]["B15"].value == "Monthly" and m["B14"].value == pytest.approx(STARTER["t_lev_irr"], abs=1e-6)
    assert (d["Capital spending set aside at closing"], d["Capital spending paid with new equity later"]) == (pytest.approx(0.4 * K), pytest.approx(0.6 * K))
    text = to_markdown(build_memo(load_model(data, "x.xlsx", recalc=False)))
    assert "Monthly levered IRR" in text and "IRR targets measured on" in text and "Capital spending set aside at closing" in text
    from pptx import Presentation

    from oyu.deck import to_pptx

    deck = Presentation(io.BytesIO(to_pptx(load_model(data, "x.xlsx", recalc=False))))
    assert any("IRR targets are on monthly cash flows" in sh.text_frame.text for sl in deck.slides for sh in sl.shapes if sh.has_text_frame)


def test_docs_name_every_input():
    text = (ROOT / "docs" / "OFFER.md").read_text()
    assert "--inputs" in text and "Offer Price" in text
