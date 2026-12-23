"""The offer engine: a 10-year forecast from the cleaned rent roll and T-12, and the highest price that still hits
your return targets.

This is a second, independent copy of the math on the workbook's Quick Underwrite, Operating Build, Pro Forma and Offer
Price tabs, written in plain Python so the offer screen can redo it on every keystroke. The two are checked against
each other to the dollar on every download (oyu/offer.py) and in tests/test_offer.py; if you change a formula in
oyu/workbook.py or oyu/offer_tab.py, change it here too.

How the price is solved (no trial and error): every yearly cash flow is a straight line in the price and the loan,
    cash flow = a + b x price + c x loan
because the price only moves equity, percent closing costs and reassessed taxes, and each lender limit (loan-to-price,
DSCR, debt yield) is itself a straight line in the price. "Hits a 15% IRR" means the cash flows discounted at 15% add
up to zero or more, which is again a straight line, so the highest price is worked out exactly.

Months: `monthly()` spreads each year over its 12 months (loss-to-lease lease by lease, renovation premiums as units
finish, the rest evenly), and every 12 months add back up to the year. A monthly IRR is the same straight line with more
dates on it, so the offer can be solved on either.

Nothing is assumed: a blank input means what it means in the workbook (flat growth, the T-12's own share, no cost).
No web framework here, and no files: numbers in, numbers out.
"""

from __future__ import annotations

import math
import random
from dataclasses import dataclass, field
from typing import Any

MAX_HOLD = 10
N = MAX_HOLD + 1  # years 1-11; year 11 is only a 10-year hold's exit NOI
LOSSES = ("loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units")

# target key -> (label, how it's measured, kind)
TARGETS: dict[str, tuple[str, str, str]] = {
    "t_lev_irr": ("Levered IRR", "Equity in; cash flow after debt service and net sale proceeds out", "pct"),
    "t_em": ("Equity multiple", "Everything paid out / all equity put in, over the hold", "x"),
    "t_unlev_irr": ("Unlevered IRR", "Price and costs in; cash flow before debt and the net sale out", "pct"),
    "t_coc1": ("Cash-on-cash, year 1", "Year-1 cash paid out after debt service / equity put in by then", "pct"),
    "t_avg_coc": ("Average cash-on-cash", "Average yearly cash paid out over the hold / all equity put in", "pct"),
    "t_cap": ("Going-in cap rate", "Underwritten NOI (T-12 with your tax, insurance and fee changes) / price", "pct"),
    "t_yoc": ("Yield on cost", "NOI in the year you pick / (price, closing costs and capital spent through that year)", "pct"),
}

# Plain numbers. Lists are by year; see oyu/offer.py for the workbook cell behind each key.
SCALARS = {
    "price", "loan", "rate", "amort", "mgmt_pct", "taxes", "insurance", "reserves", "assess_ratio", "millage",
    "max_ltv", "min_dscr", "min_dy", "income_growth", "expense_growth", "exit_cap", "sell_costs", "closing", "closing_pct", "hold",
    "reno_cost", "reno_premium", "reno_months", "loan_fee", "fin_costs", "capex_close", "capex_upfront", "capex_equity", "reserves_close",
    "io_years", "spread", "cap_strike", "refi_year", "refi_loan", "refi_rate", "refi_amort", "refi_cost",
    "gpr", "lp_share", "pref", "promote", "hurdle2", "promote2", "yoc_year", *TARGETS,
}
LISTS = {"capex": MAX_HOLD, "reno_units": MAX_HOLD, "index": MAX_HOLD, "rent_growth": MAX_HOLD, "other_growth": MAX_HOLD,
         "loss_to_lease": N, "vacancy": N, "concessions": N, "bad_debt": N, "non_revenue_units": N}
MODES = {"gpr_mode": ("t12", "rent_roll", "typed"), "ltl_mode": ("typed", "leases"), "irr_basis": ("yearly", "monthly")}
# (lowest, highest) a value may be, so a typo such as 5.5 for 5.5% is caught instead of underwritten.
LIMITS = {
    "rate": (0, 0.25), "refi_rate": (0, 0.25), "exit_cap": (0.005, 0.25), "max_ltv": (0, 1), "min_dscr": (0.5, 5), "min_dy": (0.005, 0.5),
    "income_growth": (-0.25, 0.25), "expense_growth": (-0.25, 0.25), "rent_growth": (-0.5, 0.5), "other_growth": (-0.5, 1.0), "growth": (-0.5, 0.5),
    "sell_costs": (0, 0.2), "closing_pct": (0, 0.2), "loan_fee": (0, 0.2), "refi_cost": (0, 0.2), "mgmt_pct": (0, 0.2), "hold": (1, MAX_HOLD),
    "amort": (0, 40), "refi_amort": (0, 40), "io_years": (0, 40), "refi_year": (0, MAX_HOLD), "assess_ratio": (0, 2), "millage": (0, 200),
    "reno_months": (0, 12), "capex_upfront": (0, 1), "capex_equity": (0, 1), "spread": (0, 0.15), "index": (0, 0.25), "cap_strike": (0, 0.25), "lp_share": (0, 1), "pref": (0, 0.3),
    "promote": (0, 0.99), "hurdle2": (0, 1), "promote2": (0, 0.99), "yoc_year": (1, MAX_HOLD),
    "loss_to_lease": (-0.5, 0.9), "vacancy": (0, 0.95), "concessions": (0, 0.9), "bad_debt": (-0.1, 0.9), "non_revenue_units": (0, 0.9),
    "t_lev_irr": (0, 1), "t_unlev_irr": (0, 1), "t_em": (1, 20), "t_coc1": (0, 1), "t_avg_coc": (0, 1), "t_cap": (0.005, 0.5), "t_yoc": (0.005, 0.5),
}
WHOLE = {"hold", "yoc_year", "refi_year", "io_years"}
CAN_BE_NEGATIVE = {"income_growth", "expense_growth", "rent_growth", "other_growth", "loss_to_lease", "bad_debt"}


class InputError(ValueError):
    """An input we won't underwrite as typed, with a plain reason."""


def clean_inputs(raw: dict[str, Any] | None, expense_lines: list[str] | tuple[str, ...] = ()) -> dict[str, Any]:
    """Typed inputs as numbers: unknown keys and out-of-range values are refused with a plain message, blanks dropped."""
    out: dict[str, Any] = {}
    for k, v in (raw or {}).items():
        base = "growth" if k.startswith("growth.") else k
        if v is None or v == "":
            continue
        if k in MODES:
            if v not in MODES[k]:
                raise InputError(f"{k} has to be one of {', '.join(MODES[k])}.")
            out[k] = v
            continue
        if k in LISTS:
            if not isinstance(v, (list, tuple)) or len(v) > LISTS[k]:
                raise InputError(f"{k} is a list of up to {LISTS[k]} yearly values.")
            vals = [None if x is None or x == "" else _number(k, x) for x in v]
            if any(x is not None for x in vals):
                out[k] = vals + [None] * (LISTS[k] - len(vals))
            continue
        if k in SCALARS or (base == "growth" and k[7:] in expense_lines):
            out[k] = _number(base, v)
            continue
        raise InputError(f"Unknown input '{k}'.")
    if out.get("gpr_mode") == "typed" and not out.get("gpr"):
        out.pop("gpr_mode")
    return out


def _number(key: str, v: Any) -> float:
    if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
        raise InputError(f"{key}: '{v}' isn't a number.")
    lo, hi = LIMITS.get(key, (None, None))
    if lo is not None and not (lo - 1e-12 <= v <= hi + 1e-12):
        show = (lambda x: f"{x * 100:g}%") if hi <= 1 else (lambda x: f"{x:g}")
        raise InputError(f"{key} is {show(v)}, outside what we'll underwrite ({show(lo)} to {show(hi)}). Check for a typo, such as a missing % sign.")
    if lo is None and v < 0 and key not in CAN_BE_NEGATIVE:
        raise InputError(f"{key} can't be negative.")
    if key in WHOLE and v != int(v):
        raise InputError(f"{key} has to be a whole number.")
    return v


# ---------------------------------------------------------------- small finance functions

def npv(rate: float, flows: list[float]) -> float:
    """Value at year 0 of flows[0] (year 0), flows[1] (year 1)..."""
    t, d = 0.0, 1.0
    for f in flows:
        t += f * d
        d /= 1 + rate
    return t


def irr(flows: list[float], guess: float = 0.1) -> float | None:
    """The yearly return that brings the flows to zero, or None when there isn't one (no money in, or none back)."""
    if not flows or min(flows) >= 0 or max(flows) <= 0:
        return None
    r = guess
    for _ in range(40):  # Newton from a guess, like Excel
        f = d = 0.0
        p = 1.0
        for i, c in enumerate(flows):
            f += c * p
            p /= 1 + r
            d -= i * c * p
        if d == 0:
            break
        n = r - f / d
        if not (-0.99 < n < 50):
            break
        if abs(n - r) < 1e-12:
            return n
        r = n
    lo, hi = -0.99, 50.0
    flo = npv(lo, flows)
    if flo * npv(hi, flows) > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        if flo * npv(mid, flows) > 0:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def irr_monthly(flows: list[float]) -> float | None:
    """The yearly return behind monthly cash flows: the monthly IRR compounded over 12 months."""
    m = irr(flows, 0.01)
    return None if m is None else (1 + m) ** 12 - 1


def _pmt(rate: float, months: float, balance: float) -> float:
    """Monthly payment that pays a balance off."""
    if months <= 0:
        raise InputError("The loan's amortization ends before the hold does. Use a longer amortization or a shorter hold.")
    return balance / months if rate == 0 else balance * rate / (1 - (1 + rate) ** -months)


def _balance_after_year(rate_m: float, balance: float, yearly_ds: float) -> float:
    if rate_m == 0:
        return balance - yearly_ds
    g = (1 + rate_m) ** 12
    return balance * g - yearly_ds / 12 * (g - 1) / rate_m


# ---------------------------------------------------------------- lease-by-lease roll-forward

def lease_loss_months(deal: dict, index: list[float]) -> list[float] | None:
    """Loss-to-lease as a share of that month's gross potential rent, months 1-132, worked out lease by lease.

    Each occupied unit pays its in-place rent until its lease ends, then signs at that month's market rent for 12
    months, again and again. `index` is the market rent level each year (1.0 = today's rent roll). Month-to-month and
    past-end leases reset in the first month. Subsidized units keep their gap to market: their rent is set by a
    program. A lease with no end date printed is taken to reset after 12 months (counted in deal['leases_no_end'])."""
    leases, market = deal.get("leases"), deal.get("market_rent_monthly")
    if not leases or not market:
        return None
    lost = [0.0] * (12 * N)
    for end, rent, mkt, subsidized in leases:
        for m in range(1, 12 * N + 1):
            now = mkt * index[(m - 1) // 12]
            if subsidized:
                lost[m - 1] += (mkt - rent) * index[(m - 1) // 12]
            elif m <= end:
                lost[m - 1] += now - rent
            else:
                signed = end + 1 + 12 * ((m - end - 1) // 12)
                lost[m - 1] += now - mkt * index[(signed - 1) // 12]
    return [x / (market * index[i // 12]) for i, x in enumerate(lost)]


def lease_loss(deal: dict, index: list[float]) -> list[float] | None:
    """The same by year, years 1-11: rent is level inside a year, so each year is the average of its months."""
    by_month = lease_loss_months(deal, index)
    return None if by_month is None else [sum(by_month[12 * y:12 * y + 12]) / 12 for y in range(N)]


# ---------------------------------------------------------------- the forecast, before price

@dataclass
class Projection:
    """Everything that doesn't depend on the price: years 1-11 in lists (index 0 = year 1)."""

    hold: int
    lines: dict[str, list[float]]  # category -> years 1-11, losses negative; taxes exclude the price-driven part
    added_rent: list[float]
    noi: list[float]  # before taxes that move with the price
    tax_slope: list[float]  # yearly taxes per $1 of price (0 unless you typed a reassessment and no tax figure)
    reserves: list[float]
    capex: list[float]
    noi_uw: float  # Quick Underwrite NOI (T-12 with your changes), before price-driven taxes
    reserves_uw: float
    unit_ds: list[float]  # yearly debt service per $1 of loan
    unit_end: list[float]  # year-end balance per $1 of loan
    fixed_ds: list[float]  # debt service on a refinance loan (a dollar amount you type)
    fixed_end: list[float]
    rates: list[float]
    refi: int  # year of the refinance, 0 = none
    refi_net_fixed: float
    a: list[float] = field(default_factory=list)  # levered cash flow = a + b x price + c x loan, years 0-10
    b: list[float] = field(default_factory=list)
    c: list[float] = field(default_factory=list)
    ua: list[float] = field(default_factory=list)  # unlevered: ua + b x price
    # Who pays for `capex`, years 1-10 (0 after the hold): money set aside at closing, new equity in the year it's
    # spent, or the property's own cash flow. The three always add back up to capex.
    capex_set: list[float] = field(default_factory=list)
    capex_eq: list[float] = field(default_factory=list)
    capex_cash: list[float] = field(default_factory=list)
    ltl_months: list[float] | None = None  # loss-to-lease as a share of rent by month, when it's worked out by lease


def _v(inp: dict, key: str) -> float:
    return inp.get(key) or 0.0


def hold_years(inp: dict) -> int:
    return int(inp.get("hold") or 5)


def rent_index(inp: dict) -> list[float]:
    """Market rent level by year, year 1 = 1.0: your year-by-year growth, else the income growth."""
    g, rg = _v(inp, "income_growth"), inp.get("rent_growth") or [None] * MAX_HOLD
    out = [1.0]
    for i in range(MAX_HOLD):
        out.append(out[-1] * (1 + (g if rg[i] is None else rg[i])))
    return out


def project(deal: dict, inp: dict) -> Projection:
    H = hold_years(inp)
    t12, exp12 = deal["income"], deal["expenses"]
    g, eg = _v(inp, "income_growth"), _v(inp, "expense_growth")
    gpr12 = t12.get("gpr", 0.0)

    # ---- revenue (Operating Build)
    mode = inp.get("gpr_mode", "typed" if inp.get("gpr") else "t12")
    if mode == "rent_roll" and not deal.get("market_rent_monthly"):
        raise InputError("There's no market rent on the rent roll to start year 1 from. Use the T-12's rent instead.")
    gpr1 = {"t12": gpr12, "rent_roll": (deal.get("market_rent_monthly") or 0) * 12, "typed": _v(inp, "gpr")}[mode]
    idx, ltl = rent_index(inp), None
    lines: dict[str, list[float]] = {"gpr": [gpr1 * x for x in idx]}
    gpr = lines["gpr"]
    for k in LOSSES:
        typed = inp.get(k) or [None] * N
        if k == "loss_to_lease" and inp.get("ltl_mode") == "leases":
            ltl = lease_loss_months(deal, idx)
            if ltl is None:
                raise InputError("The rent roll has no leases to roll forward. Type a loss-to-lease % instead.")
            typed = [sum(ltl[12 * y:12 * y + 12]) / 12 for y in range(N)]
        row: list[float] = []
        for y in range(N):
            if typed[y] is not None:
                row.append(-typed[y] * gpr[y])
            elif y == 0:
                row.append(t12.get(k, 0.0) / gpr12 * gpr[0] if gpr12 else t12.get(k, 0.0))
            else:
                row.append(row[-1] / gpr[y - 1] * gpr[y] if gpr[y - 1] else row[-1])
        lines[k] = row
    og = inp.get("other_growth") or [None] * MAX_HOLD
    other = [t12.get("other_income", 0.0)]
    for i in range(MAX_HOLD):
        other.append(other[-1] * (1 + (g if og[i] is None else og[i])))
    lines["other_income"] = other
    lines["unmapped_income"] = [t12.get("unmapped_income", 0.0) * (1 + g) ** y for y in range(N)]

    # ---- renovations
    ru = inp.get("reno_units") or [None] * MAX_HOLD
    done, added, reno_cost = 0.0, [], []
    for y in range(N):
        n = (ru[y] or 0.0) if y < MAX_HOLD else 0.0
        added.append(_v(inp, "reno_premium") * (done * 12 + n * min(12, _v(inp, "reno_months"))))
        reno_cost.append(n * _v(inp, "reno_cost"))
        done += n
    income = [sum(lines[k][y] for k in ("gpr", *LOSSES, "other_income", "unmapped_income")) + added[y] for y in range(N)]

    # ---- expenses
    pct = inp.get("mgmt_pct")
    slope1 = 0.0
    if inp.get("taxes") is None and _v(inp, "assess_ratio") > 0 and _v(inp, "millage") > 0:
        slope1 = inp["assess_ratio"] * inp["millage"] / 1000
    ex: dict[str, list[float]] = {}
    for k, base in exp12.items():
        gr = inp.get(f"growth.{k}")
        gr = eg if gr is None else gr
        if k == "management_fee" and pct is not None:
            ex[k] = [pct * income[y] for y in range(N)]
            continue
        first = base
        if k == "taxes":
            first = inp["taxes"] if inp.get("taxes") is not None else (0.0 if slope1 else base)
        elif k == "insurance" and inp.get("insurance") is not None:
            first = inp["insurance"]
        ex[k] = [first * (1 + gr) ** y for y in range(N)]
        if k == "taxes":
            slope = [slope1 * (1 + gr) ** y for y in range(N)]
    lines.update(ex)
    noi = [income[y] - sum(r[y] for r in ex.values()) for y in range(N)]
    inc12 = sum(t12.values())
    uw = inc12 - sum(exp12.values())
    uw -= (pct * inc12 - exp12.get("management_fee", 0.0)) if pct is not None else 0.0
    uw -= ex["taxes"][0] - exp12.get("taxes", 0.0)
    uw -= ex["insurance"][0] - exp12.get("insurance", 0.0)

    units = deal.get("units") or 0
    rsv = _v(inp, "reserves") * units
    cx = inp.get("capex") or [None] * MAX_HOLD
    capex = [(cx[y] or 0.0) + reno_cost[y] for y in range(MAX_HOLD)]
    up, eq = _v(inp, "capex_upfront"), _v(inp, "capex_equity")
    held = [k if y < H else 0.0 for y, k in enumerate(capex)]

    # ---- debt per $1 of loan, plus a refinance loan typed in dollars
    rate, am, io = _v(inp, "rate"), _v(inp, "amort"), _v(inp, "io_years")
    ix, sp, strike = inp.get("index") or [None] * MAX_HOLD, inp.get("spread"), inp.get("cap_strike")
    ry = int(_v(inp, "refi_year"))
    refi = ry if 1 <= ry < H and _v(inp, "refi_loan") > 0 else 0
    unit_ds, unit_end, fds, fend, rates = [], [], [], [], []
    bal, fbal = 1.0, 0.0
    for y in range(1, MAX_HOLD + 1):
        if refi and y > refi:
            r = _v(inp, "refi_rate")
            ram = _v(inp, "refi_amort")
            if y > H:  # after the sale: not needed, and the term may have run out
                ds = fbal = 0.0
            else:
                ds = fbal * r if ram == 0 else 12 * _pmt(r / 12, ram * 12 - 12 * (y - 1 - refi), fbal)
                fbal = _balance_after_year(r / 12, fbal, ds)
            unit_ds.append(0.0), unit_end.append(0.0), fds.append(ds), fend.append(fbal), rates.append(r)
            continue
        r = rate
        if sp is not None and ix[y - 1] is not None:
            r = (ix[y - 1] if strike is None else min(ix[y - 1], strike)) + sp
        if y > H:
            ds = bal = 0.0
        else:
            ds = bal * r if am == 0 or y <= io else 12 * _pmt(r / 12, am * 12 - 12 * max(0, y - 1 - io), bal)
            bal = _balance_after_year(r / 12, bal, ds)
        unit_ds.append(ds), unit_end.append(bal), rates.append(r)
        if refi and y == refi:
            fbal = _v(inp, "refi_loan")
        fds.append(0.0), fend.append(0.0)
    p = Projection(H, lines, added, noi, slope, [rsv] * MAX_HOLD, capex, uw, rsv, unit_ds, unit_end, fds, fend, rates, refi,
                   _v(inp, "refi_loan") * (1 - _v(inp, "refi_cost")) if refi else 0.0,
                   capex_set=[k * up for k in held], capex_eq=[k * (1 - up) * eq for k in held], capex_cash=[k * (1 - up) * (1 - eq) for k in held],
                   ltl_months=ltl)

    # ---- each year's cash flow as a + b x price + c x loan
    cap, keep = _v(inp, "exit_cap"), 1 - _v(inp, "sell_costs")
    # Money set aside for later capital spending goes in at closing. Spending paid with new equity is cash in and cash out
    # in the same year, so it doesn't move the yearly cash flow (or the IRR); it counts as equity in the multiple.
    close = _v(inp, "closing") + _v(inp, "capex_close") + _v(inp, "reserves_close") + sum(p.capex_set)
    p.ua = [-close]
    p.a = [-close - _v(inp, "fin_costs")]
    p.b = [-(1 + _v(inp, "closing_pct"))]
    p.c = [1 - _v(inp, "loan_fee")]
    for y in range(1, MAX_HOLD + 1):
        i = y - 1
        if y > H:
            for z in (p.ua, p.a, p.b, p.c):
                z.append(0.0)
            continue
        ua = noi[i] - rsv - capex[i] + p.capex_set[i]
        a, b, c = ua - fds[i], -slope[i], -unit_ds[i]
        if y == refi:
            a += p.refi_net_fixed
            c -= unit_end[i]
        if y == H and cap > 0:
            sale, move = noi[y] / cap * keep, slope[y] / cap * keep
            ua += sale
            a += sale - fend[i]
            b -= move
            c -= unit_end[i]
        p.ua.append(ua), p.a.append(a), p.b.append(b), p.c.append(c)
    return p


# ---------------------------------------------------------------- the same forecast by month

@dataclass
class Months:
    """The forecast by month. Flows are a + b x price + c x loan again: index 0 = closing, then months 1-120 (0 after
    the sale). Every 12 months add up to the year in Projection."""

    income: list[float]  # total income, months 1-120, before price or loan
    noi: list[float]  # before taxes that move with the price
    a: list[float]
    b: list[float]
    c: list[float]
    ua: list[float]


def monthly(inp: dict, p: Projection) -> Months:
    """Rent and most costs are level inside a year. What isn't: loss-to-lease worked out by lease, renovation premiums
    (units done in a year earn in its last `reno_months` months), and the management fee, which follows income. A
    refinance and the sale land in the last month of their year."""
    H, done = p.hold, 0.0
    ru, prem, k = inp.get("reno_units") or [None] * MAX_HOLD, _v(inp, "reno_premium"), min(12, _v(inp, "reno_months"))
    out = Months([], [], [p.a[0]], [p.b[0]], [p.c[0]], [p.ua[0]])
    taxes_etc = [n for n in p.lines if n not in LOSSES and n not in ("gpr", "other_income", "unmapped_income")]
    for y in range(MAX_HOLD):
        n = ru[y] or 0.0
        gpr = p.lines["gpr"][y]
        year = sum(p.lines[x][y] for x in ("gpr", *LOSSES, "other_income", "unmapped_income")) + p.added_rent[y]
        even = year - p.added_rent[y] - (p.lines["loss_to_lease"][y] if p.ltl_months else 0.0)
        fee = p.lines.get("management_fee", [0.0] * N)[y]
        costs = sum(p.lines[x][y] for x in taxes_etc) - fee
        # What the year holds besides running cash flow: refinance proceeds and the sale, in its last month.
        run = p.noi[y] - p.reserves[y] - p.capex[y] + p.capex_set[y] if y < H else 0.0
        ends = (p.a[y + 1] - run + (p.fixed_ds[y] if y < H else 0.0), p.b[y + 1] + (p.tax_slope[y] if y < H else 0.0),
                p.c[y + 1] + (p.unit_ds[y] if y < H else 0.0), p.ua[y + 1] - run)
        for m in range(1, 13):
            inc = even / 12 + prem * (done + n * max(0.0, min(1.0, m - 12 + k)))
            if p.ltl_months:
                inc -= p.ltl_months[12 * y + m - 1] * gpr / 12
            noi = inc - costs / 12 - (fee * inc / year if year else fee / 12)
            out.income.append(inc), out.noi.append(noi)
            if y >= H:
                for z in (out.a, out.b, out.c, out.ua):
                    z.append(0.0)
                continue
            last = m == 12
            ua = noi - (p.reserves[y] + p.capex[y] - p.capex_set[y]) / 12
            out.a.append(ua - p.fixed_ds[y] / 12 + (ends[0] if last else 0.0))
            out.b.append(-p.tax_slope[y] / 12 + (ends[1] if last else 0.0))
            out.c.append(-p.unit_ds[y] / 12 + (ends[2] if last else 0.0))
            out.ua.append(ua + (ends[3] if last else 0.0))
        done += n
    return out


def by_month(inp: dict) -> bool:
    return inp.get("irr_basis") == "monthly"


def months_at(inp: dict, p: Projection, price: float, loan: float) -> dict:
    """The monthly cash flows at a price and loan: what comes in, what each month has to cover, and who puts cash in."""
    m, H = monthly(inp, p), p.hold
    lev = [m.a[i] + m.b[i] * price + m.c[i] * loan for i in range(12 * MAX_HOLD + 1)]
    unlev = [m.ua[i] + m.b[i] * price for i in range(12 * MAX_HOLD + 1)]
    yr = lambda row: [row[i // 12] / 12 for i in range(12 * H)]  # noqa: E731
    noi = [m.noi[i] - p.tax_slope[i // 12] / 12 * price for i in range(12 * H)]
    ds = yr([p.unit_ds[y] * loan + p.fixed_ds[y] for y in range(MAX_HOLD)])
    rsv, cash, eq, held = yr(p.reserves), yr(p.capex_cash), yr(p.capex_eq), yr(p.capex_set)
    after = [noi[i] - rsv[i] - cash[i] - ds[i] for i in range(12 * H)]
    left, bal, balance = sum(p.capex_set), loan, []
    for i in range(12 * H):
        y = i // 12
        r = p.rates[y] / 12
        bal = bal * (1 + r) - ds[i]
        balance.append(bal)
        if p.refi and i == 12 * p.refi - 1:
            bal = _v(inp, "refi_loan")
    set_aside = []
    for x in held:
        left -= x
        set_aside.append(left)
    short = [i for i, x in enumerate(after) if x < -0.005]
    paid_in, low = 0.0, 0.0  # the most equity in the deal at any point: closing plus whatever is called before cash comes back
    for f in lev[:12 * H + 1]:
        paid_in += f
        low = min(low, paid_in)
    return {"income": m.income[:12 * H], "noi": noi, "reserves": rsv, "capex_cash": cash, "capex_equity": eq, "capex_set": held, "set_aside": set_aside,
            "debt_service": ds, "after": after, "levered": lev[:12 * H + 1], "unlevered": unlev[:12 * H + 1], "balance": balance,
            "short": {"months": len(short), "total": -sum(after[i] for i in short), "worst": -min(after) if short else 0.0,
                      "first": short[0] + 1 if short else None, "worst_month": after.index(min(after)) + 1 if short else None},
            "peak_equity": -low}


# ---------------------------------------------------------------- the loan and the price

def loan_limits(inp: dict, p: Projection) -> list[tuple[str, float, float]]:
    """The loan as straight lines in the price: (limit, p, q) means loan <= p + q x price. Your lender's limits when any
    is typed; else the loan amount you typed; else none."""
    out: list[tuple[str, float, float]] = []
    rate, am = _v(inp, "rate"), _v(inp, "amort")
    s = p.tax_slope[0]
    if inp.get("max_ltv") is not None:
        out.append(("LTV", 0.0, inp["max_ltv"]))
    if _v(inp, "min_dscr") > 0 and rate > 0:
        k = rate if am == 0 else 12 * _pmt(rate / 12, am * 12, 1.0)  # yearly debt service per $1 of loan
        out.append(("DSCR", (p.noi_uw - p.reserves_uw) / inp["min_dscr"] / k, -s / inp["min_dscr"] / k))
    if _v(inp, "min_dy") > 0:
        out.append(("Debt yield", p.noi_uw / inp["min_dy"], -s / inp["min_dy"]))
    if not out and _v(inp, "loan") > 0:
        out.append(("Your loan amount", inp["loan"], 0.0))
    return out


def loan_at(limits: list[tuple[str, float, float]], price: float) -> tuple[float, str]:
    if not limits:
        return 0.0, ""
    name, amt = min(((n, a + b * price) for n, a, b in limits), key=lambda x: x[1])
    return max(0.0, amt), name


def _target_line(key: str, t: float, inp: dict, p: Projection, mo: Months | None = None) -> tuple[float, float, float]:
    """The target as A + B x price + C x loan >= 0. `mo` = measure the IRR targets on monthly cash flows."""
    H, z, d = p.hold, mo or p, (1 + t) ** (1 / 12) - 1 if mo else t
    if key == "t_lev_irr":
        return npv(d, z.a), npv(d, z.b), npv(d, z.c)
    if key == "t_unlev_irr":
        return npv(d, z.ua), npv(d, z.b), 0.0
    called = sum(p.capex_eq)  # equity put in after closing: more in, and as much more out
    if key == "t_em":
        return sum(p.a[1:]) + called + t * (p.a[0] - called), sum(p.b[1:]) + t * p.b[0], sum(p.c[1:]) + t * p.c[0]
    cash = [p.noi[y] - p.reserves[y] - p.capex_cash[y] - p.fixed_ds[y] for y in range(H)]
    if key == "t_coc1":
        return cash[0] + t * (p.a[0] - p.capex_eq[0]), -p.tax_slope[0] + t * p.b[0], -p.unit_ds[0] + t * p.c[0]
    if key == "t_avg_coc":
        return (sum(cash) / H + t * (p.a[0] - called), -sum(p.tax_slope[:H]) / H + t * p.b[0], -sum(p.unit_ds[:H]) / H + t * p.c[0])
    if key == "t_cap":
        return p.noi_uw, -(p.tax_slope[0] + t), 0.0
    n = min(int(inp.get("yoc_year") or 1), H)
    return p.noi[n - 1] - t * (-p.ua[0] - sum(p.capex_set) + sum(p.capex[:n])), -p.tax_slope[n - 1] + t * p.b[0], 0.0


def solve(inp: dict, p: Projection) -> dict:
    """The highest price each target allows, and the lowest of them: the most you can pay and still hit every target."""
    limits = loan_limits(inp, p)
    mo = monthly(inp, p) if by_month(inp) and (inp.get("t_lev_irr") is not None or inp.get("t_unlev_irr") is not None) else None
    needs_rate = bool(limits) and min(p.rates[:p.hold]) <= 0  # a year with no rate would be free money
    rows, best = [], None
    for key, (label, _, _) in TARGETS.items():
        t = inp.get(key)
        if t is None:
            continue
        why, price = "", None
        if key in ("t_lev_irr", "t_em", "t_unlev_irr") and not inp.get("exit_cap"):
            why = "Needs an exit cap rate"
        elif needs_rate and key in ("t_lev_irr", "t_em", "t_coc1", "t_avg_coc"):
            why = "Needs an interest rate"
        else:
            A, B, C = _target_line(key, t, inp, p, mo)
            roots = [-(A + C * a) / (B + C * b) for _, a, b in limits if B + C * b < 0] if C else []
            if limits and C and len(roots) == len(limits):
                price = min(roots) if C > 0 else max(roots)
                if loan_at(limits, price)[0] <= 0:  # NOI too low for these limits: no loan at all
                    price = -A / B
            elif B < 0:
                price = -A / B
            if price is None or price <= 0:
                price, why = None, "No price above $0 reaches this target"
        loan, limit = loan_at(limits, price) if price else (None, "")
        rows.append({"key": key, "label": label, "target": t, "price": price, "loan": loan, "limit": limit, "why": why})
        if price is not None and (best is None or price < best["price"]):
            best = rows[-1]
    blocked = any(r["price"] is None for r in rows)  # a target that can't be met (or isn't ready) means there's no offer yet
    return {"rows": rows, "offer": None if blocked or best is None else best["price"],
            "binding": None if blocked or best is None else best["key"], "loan": None if blocked or best is None else best["loan"],
            "limit": "" if blocked or best is None else best["limit"], "limits": [n for n, _, _ in limits]}


def max_offer(deal: dict, inp: dict) -> float | None:
    return solve(inp, project(deal, inp))["offer"]


# ---------------------------------------------------------------- returns at a price

def returns_at(deal: dict, inp: dict, p: Projection, price: float, loan: float | None = None, months: bool = False) -> dict:
    """Every return and the yearly cash flows at one price, with the loan your limits allow there (or `loan`)."""
    H = p.hold
    if loan is None:
        loan, limit = loan_at(loan_limits(inp, p), price)
    else:
        limit = ""
    lev = [p.a[y] + p.b[y] * price + p.c[y] * loan for y in range(MAX_HOLD + 1)]
    unlev = [p.ua[y] + p.b[y] * price for y in range(MAX_HOLD + 1)]
    noi = [p.noi[y] - p.tax_slope[y] * price for y in range(N)]
    ds = [p.unit_ds[y] * loan + p.fixed_ds[y] for y in range(MAX_HOLD)]
    before = [noi[y] - p.reserves[y] - (p.capex_cash[y] if y < H else p.capex[y]) for y in range(MAX_HOLD)]
    after = [before[y] - ds[y] for y in range(MAX_HOLD)]
    equity, called = -lev[0], sum(p.capex_eq)
    cap, uw, uw_ds = inp.get("exit_cap"), p.noi_uw - p.tax_slope[0] * price, ds[0]
    ready = not (loan > 0 and min(p.rates[:H]) <= 0) and equity > 0
    n = min(int(inp.get("yoc_year") or 1), H)
    units = deal.get("units") or 0
    out = {
        "price": price, "loan": loan, "limit": limit, "equity": equity, "price_per_unit": price / units if units else None,
        "ltv": loan / price if price else None, "noi_uw": uw, "cap": uw / price if price else None,
        "dscr": (uw - p.reserves_uw) / uw_ds if uw_ds else None, "debt_yield": uw / loan if loan else None,
        "unlev_irr": irr(unlev[:H + 1]) if cap else None, "lev_irr": irr(lev[:H + 1]) if cap and ready else None,
        "em": (sum(lev[1:]) + called) / (equity + called) if cap and ready else None, "coc1": after[0] / (equity + p.capex_eq[0]) if ready else None,
        "avg_coc": sum(after[:H]) / H / (equity + called) if ready else None, "equity_called": called, "set_aside": sum(p.capex_set), "profit": sum(lev) if cap and ready else None,
        "yoc": noi[n - 1] / (-unlev[0] - sum(p.capex_set) + sum(p.capex[:n])), "yoc_year": n, "hold": H,
        "sale_price": noi[H] / cap if cap else None, "levered": lev, "unlevered": unlev, "noi": noi, "debt_service": ds,
        "cash_before_debt": before, "cash_after_debt": after,
        "balance": [p.unit_end[y] * loan + p.fixed_end[y] for y in range(MAX_HOLD)],
        "taxes": [p.lines["taxes"][y] + p.tax_slope[y] * price for y in range(N)],
    }
    if by_month(inp) or months:
        m = months_at(inp, p, price, loan)
        out["lev_irr_monthly"] = irr_monthly(m["levered"]) if cap and ready else None
        out["unlev_irr_monthly"] = irr_monthly(m["unlevered"]) if cap else None
        out["months"] = m if months else None
    # the IRRs your targets are measured on
    out["lev_irr_used"], out["unlev_irr_used"] = (out[k + ("_monthly" if by_month(inp) else "")] for k in ("lev_irr", "unlev_irr"))
    out["waterfall"] = waterfall(inp, lev, p.capex_eq) if cap and ready else None
    return out


def waterfall(inp: dict, flows: list[float], paid_in: list[float] | None = None) -> dict | None:
    """The Pro Forma tab's GP / LP waterfall on the levered cash flows; None without an LP share. `paid_in` is equity
    put in after closing for capital spending, by year: called from both partners and paid out through the tiers."""
    sh = _v(inp, "lp_share")
    if not 0 < sh <= 1 or flows[0] >= 0:
        return None
    pref, p1, h2, p2 = _v(inp, "pref"), _v(inp, "promote"), inp.get("hurdle2"), _v(inp, "promote2")
    b1 = b2 = -flows[0] * sh
    lp, gp, promote = [flows[0] * sh], [flows[0] * (1 - sh)], 0.0
    extra = paid_in or [0.0] * (len(flows) - 1)
    for f, k in zip(flows[1:], extra):
        call, dist = k + max(0.0, -(f + k)), max(0.0, f + k)
        b1 = b1 * (1 + pref) + call * sh
        b2 = b2 * (1 + (h2 or 0.0)) + call * sh
        t1 = min(dist, b1 / sh)
        rest = dist - t1
        t2 = rest if h2 is None else min(rest, max(0.0, b2 - t1 * sh) / ((1 - p1) * sh))
        got = t1 * sh + t2 * (1 - p1) * sh + (rest - t2) * (1 - p2) * sh
        b1, b2 = max(0.0, b1 - got), max(0.0, b2 - got)
        lp.append(got - call * sh)
        gp.append(dist - got - call * (1 - sh))
        promote += dist - got - (1 - sh) * dist
    return {"lp_irr": irr(lp), "lp_em": (sum(lp[1:]) + sum(extra) * sh) / (-lp[0] + sum(extra) * sh), "gp_irr": irr(gp) if sh < 1 else None, "promote": promote}


# ---------------------------------------------------------------- what moves the offer

# driver -> (label, step shown on the "what moves your offer" chart, kind)
DRIVERS: dict[str, tuple[str, float, str]] = {
    "exit_cap": ("Exit cap rate", 0.0025, "pct"),
    "income_growth": ("Rent and income growth", 0.005, "pct"),
    "expense_growth": ("Expense growth", 0.005, "pct"),
    "rate": ("Interest rate", 0.0025, "pct"),
    "vacancy": ("Vacancy", 0.01, "pct"),
}


def driver_value(deal: dict, inp: dict, d: str) -> float | None:
    """What a driver is now, as one number (year 1 where it's typed by year)."""
    if d == "vacancy":
        typed = (inp.get("vacancy") or [None])[0]
        gpr = deal["income"].get("gpr", 0.0)
        return typed if typed is not None else (-deal["income"].get("vacancy", 0.0) / gpr if gpr else None)
    if d == "rate" and inp.get("spread") is not None and (inp.get("index") or [None])[0] is not None:
        return None  # a floating loan has a rate a year, not one number
    v = inp.get(d)
    return 0.0 if v is None and d in ("income_growth", "expense_growth") else v


def shift(deal: dict, inp: dict, d: str, by: float) -> dict:
    """The inputs with one driver moved by `by` in every year (year-by-year values you typed move with it)."""
    out = dict(inp)
    out[d] = (driver_value(deal, inp, d) or 0.0) + by
    if d == "vacancy":
        old = inp.get("vacancy") or [None] * N
        out[d] = [max(0.0, driver_value(deal, inp, d) + by)] + [None if x is None else max(0.0, x + by) for x in old[1:]]  # type: ignore[operator]
    also = {"income_growth": ("rent_growth", "other_growth")}.get(d, ())
    for k in also:
        if inp.get(k):
            out[k] = [None if x is None else x + by for x in inp[k]]
    if d == "expense_growth":
        for k in inp:
            if k.startswith("growth."):
                out[k] = inp[k] + by
    return out


def _usable(deal: dict, inp: dict, base: dict) -> list[str]:
    """Drivers that exist on this deal: no exit cap typed = no exit cap bar, no loan = no rate bar."""
    out = []
    for d in DRIVERS:
        v = driver_value(deal, inp, d)
        if v is None or (d in ("exit_cap", "rate") and not v) or (d == "rate" and not base["limits"]):
            continue
        out.append(d)
    return out


def movers(deal: dict, inp: dict, base: dict) -> list[dict]:
    """How far the offer moves when each driver moves one step either way, biggest first."""
    out = []
    for d in _usable(deal, inp, base):
        label, step, _ = DRIVERS[d]
        lo, hi = (max_offer(deal, shift(deal, inp, d, s)) for s in (-step, step))
        if lo is None or hi is None:
            continue
        out.append({"key": d, "label": label, "step": step, "value": driver_value(deal, inp, d),
                    "down": lo - base["offer"], "up": hi - base["offer"]})
    return sorted(out, key=lambda x: -max(abs(x["down"]), abs(x["up"])))


# how far we'll look for each driver when asking what would have to be true
_REACH = {"exit_cap": (-0.05, 0.05), "income_growth": (-0.08, 0.08), "expense_growth": (-0.08, 0.08), "rate": (-0.06, 0.06), "vacancy": (-0.5, 0.5)}


def believe(deal: dict, inp: dict, price: float, base: dict) -> list[dict]:
    """What you'd have to believe to pay `price` and still hit every target: each driver moved alone until the offer
    equals it. `needs` is None when no believable value of that driver gets there by itself."""
    out = []
    for d in _usable(deal, inp, base):
        now = driver_value(deal, inp, d) or 0.0
        lo, hi = _REACH[d]
        if d in ("exit_cap", "rate"):
            lo = max(lo, 0.01 - now)
        if d == "vacancy":
            lo = max(lo, -now)

        def gap(by: float) -> float | None:
            v = max_offer(deal, shift(deal, inp, d, by))  # noqa: B023  called at once, in this turn of the loop
            return None if v is None else v - price

        glo, ghi, needs = gap(lo), gap(hi), None
        glo, ghi = (-price if glo is None else glo), (-price if ghi is None else ghi)
        if glo * ghi <= 0:
            for _ in range(36):
                mid = (lo + hi) / 2
                g = gap(mid)
                g = -price if g is None else g
                if (g > 0) == (glo > 0):
                    lo = mid
                else:
                    hi = mid
            needs = now + (lo + hi) / 2
        out.append({"key": d, "label": DRIVERS[d][0], "now": now, "needs": needs})
    return out


def grid(deal: dict, inp: dict, growth_step: float = 0.005, cap_step: float = 0.0025) -> dict | None:
    """The offer at five income growth rates (down) and five exit caps (across), a step apart from yours."""
    if not inp.get("exit_cap"):
        return None
    ks = (-2, -1, 0, 1, 2)
    g0 = driver_value(deal, inp, "income_growth") or 0.0
    caps = [inp["exit_cap"] + k * cap_step for k in ks]
    rows = []
    for k in ks:
        moved = shift(deal, inp, "income_growth", k * growth_step)
        rows.append({"growth": g0 + k * growth_step, "offers": [max_offer(deal, {**moved, "exit_cap": c}) if c > 0.002 else None for c in caps]})
    return {"caps": caps, "rows": rows}


def by_hold(deal: dict, inp: dict, price: float | None) -> list[dict]:
    """The offer, and the levered IRR at `price`, if you sold at the end of each year 1-10."""
    out = []
    for h in range(1, MAX_HOLD + 1):
        i = {**inp, "hold": h}
        p = project(deal, i)
        r = returns_at(deal, i, p, price) if price else {}
        out.append({"hold": h, "offer": solve(i, p)["offer"], "lev_irr": r.get("lev_irr_used"), "em": r.get("em")})
    return out


def _versions(deal: dict, inp: dict, price: float | None, versions: list[tuple[str, dict, bool]]) -> list[dict]:
    out = []
    for label, change, yours in versions:
        i = {k: v for k, v in {**inp, **change}.items() if v is not None}
        p = project(deal, i)
        r = returns_at(deal, i, p, price, months=True) if price else None
        out.append({"label": label, "yours": yours, "offer": solve(i, p)["offer"], **({k: r[k] for k in ("lev_irr_used", "em", "coc1", "loan", "dscr", "equity", "equity_called")} if r else {}),
                    "balance": r["balance"][p.hold - 1] if r else None, "short": r["months"]["short"] if r else None})
    return out


def funding_versions(deal: dict, inp: dict, price: float | None) -> list[dict] | None:
    """The same capital plan paid for three ways (and yours, if it's a mix), so the choice can be read side by side."""
    p = project(deal, inp)
    if not sum(p.capex[:p.hold]):
        return None
    up, eq = _v(inp, "capex_upfront"), _v(inp, "capex_equity")
    mine = "closing" if up == 1 else "mix" if up or 0 < eq < 1 else "equity" if eq else "cash"
    rows = [("As it's spent, from cash flow", {"capex_upfront": None, "capex_equity": None}, mine == "cash"),
            ("As it's spent, with new equity", {"capex_upfront": None, "capex_equity": 1.0}, mine == "equity"),
            ("All set aside at closing", {"capex_upfront": 1.0, "capex_equity": None}, mine == "closing")]
    return _versions(deal, inp, price, rows + ([("Your mix", {}, True)] if mine == "mix" else []))


def payment_versions(deal: dict, inp: dict, price: float | None) -> list[dict] | None:
    """The same loan terms with no, some and all interest-only years. Needs a rate, an amortization and a loan."""
    H, am, io = hold_years(inp), _v(inp, "amort"), int(_v(inp, "io_years"))
    if not am or not _v(inp, "rate") or not loan_limits(inp, project(deal, inp)):
        return None
    if io >= H:
        return _versions(deal, inp, price, [("Amortizing from day one", {"io_years": None}, False), (f"Interest-only for the {H}-year hold", {}, True)])
    rows = [("Amortizing from day one", {"io_years": None}, io == 0)]
    if io:
        rows.append((f"Interest-only {io} year{'s' if io > 1 else ''}, then amortizing", {}, True))
    return _versions(deal, inp, price, rows + [(f"Interest-only for the {H}-year hold", {"io_years": float(H)}, False)])


def range_test(deal: dict, inp: dict, ranges: dict[str, list[float]], price: float | None = None, draws: int = 1000, seed: int = 1) -> dict:
    """Thousands of versions of your deal instead of one. Each draw picks every driver you gave a range for (low, high),
    most often near your base input (a triangular spread; drivers move independently of each other), and solves the
    offer again. The share of draws whose offer is at or above a price is how often that price still hits every target.
    The ranges are yours: this measures what your own ranges imply, not what the market will do. Same seed, same answer."""
    picked = {}
    for d, r in (ranges or {}).items():
        if d not in DRIVERS:
            raise InputError(f"Unknown range '{d}'.")
        if not r or r[0] in (None, "") or r[1] in (None, ""):
            continue
        lo, hi = (_number(d, float(x)) for x in r)
        if lo > hi:
            raise InputError(f"{DRIVERS[d][0]}: the low end of the range is above the high end.")
        now = driver_value(deal, inp, d)
        if now is None or (d in ("exit_cap", "rate") and not now):
            raise InputError(f"{DRIVERS[d][0]}: type your base input first, then its range.")
        if not lo - 1e-12 <= now <= hi + 1e-12:
            raise InputError(f"{DRIVERS[d][0]}: your base input ({now:.2%}) has to sit inside its range ({lo:.2%} to {hi:.2%}).")
        picked[d] = (lo, hi, now)
    if not picked:
        raise InputError("Give at least one driver a low and a high.")
    base = solve(inp, project(deal, inp))
    if base["offer"] is None:
        raise InputError("There's no offer to test yet. Set at least one return target, and the inputs it needs.")
    rng = random.Random(seed)
    test = price or base["offer"]
    offers, irrs, none = [], [], 0
    for _ in range(draws):
        i = inp
        for d, (lo, hi, now) in picked.items():
            i = shift(deal, i, d, (rng.triangular(lo, hi, min(hi, max(lo, now))) if hi > lo else lo) - now)
        p = project(deal, i)
        o = solve(i, p)["offer"]
        offers.append(o or 0.0)
        none += o is None
        r = returns_at(deal, i, p, test)["lev_irr_used"]
        if r is not None:
            irrs.append(r)
    offers.sort()
    irrs.sort()
    at = lambda xs, q: xs[min(len(xs) - 1, int(q * len(xs)))] if xs else None  # noqa: E731
    chance = lambda x: sum(o >= x for o in offers) / draws  # noqa: E731
    lo, hi = at(offers, 0.01), at(offers, 0.99)
    pts = [lo + (hi - lo) * i / 40 for i in range(41)]
    return {"draws": draws, "price": test, "chance": chance(test), "offer": base["offer"], "chance_at_offer": chance(base["offer"]),
            "offers": {f"p{q}": at(offers, q / 100) for q in (10, 25, 50, 75, 90)}, "curve": [[x, chance(x)] for x in pts],
            # the price that still works in 50 / 75 / 90% of the draws
            "price_for": {str(c): at(offers, 1 - c / 100) for c in (50, 75, 90)},
            "irr": {f"p{q}": at(irrs, q / 100) for q in (10, 50, 90)}, "no_offer": none, "drivers": sorted(picked)}
