"""Between the files and the offer screen: what the engine starts from, what your documents suggest, and the workbook
with your inputs typed in.

- `deal_from(report)`: the cleaned numbers the forecast starts from (the same ones the workbook's tabs hold).
- `suggestions(report)`: values your own documents and market data print, each with where it was read. Shown next to
  the input they belong in; nothing is used until you pick it.
- `run(deal, inputs, ...)`: everything the offer screen shows, from oyu/forecast.py.
- `to_offer_workbook(report, inputs, ...)`: the full live workbook with your inputs in the yellow cells and right
  stored results. Before it's handed over, the workbook's own formulas and the engine have to agree to the dollar.

No web framework here. Nothing is stored.
"""

from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from typing import Any

from .forecast import (
    DRIVERS,
    LISTS,
    MAX_HOLD,
    TARGETS,
    InputError,
    believe,
    by_hold,
    clean_inputs,
    driver_value,
    funding_versions,
    grid,
    MODES,
    lease_loss,
    lease_loss_months,
    movers,
    payment_versions,
    project,
    range_test,
    rent_index,
    returns_at,
    solve,
)
from .header import display_name
from .pipeline import Report
from .thresholds import current
from .workbook import (
    CP,
    DB,
    GR,
    GREY,
    MC_SHEET,
    OB_EXP_HEAD,
    OB_GPR_IN,
    OB_OTHER_G,
    OB_PCT_IN,
    OB_REF,
    OB_RENT_G,
    OB_SHEET,
    PF_SHEET,
    RH,
    SN,
    SU,
    UW_SHEET,
    WF,
    CATEGORY_NAMES,
    Ctx,
    _font,
    _header_row,
    _os_rows,
    _print_setup,
    _title_block,
    _widths,
    build,
    get_column_letter,
)


@dataclass(frozen=True)
class Item:
    key: str
    label: str
    kind: str  # pct, money, num, x, years (a yearly list), mode
    blank: str  # what leaving it blank means
    sheet: str = ""
    cell: str = ""  # first cell; a yearly list runs right from it


def _i(key, label, kind, blank, sheet="", cell="") -> Item:
    return Item(key, label, kind, blank, sheet, cell)


# The offer screen's inputs in order, with the yellow cell each one fills. One list, so the screen, the workbook and
# the inputs file can't drift apart.
GROUPS: list[tuple[str, str, list[Item]]] = [
    ("Income", "Year 1 and how it grows", [
        _i("income_growth", "Rent and income growth", "pct", "Flat, no growth", PF_SHEET, "B6"),
        _i("rent_growth", "Market rent growth, by year", "years", "The growth above, every year", OB_SHEET, f"D{OB_RENT_G}"),
        _i("other_growth", "Other income growth, by year", "years", "The growth above, every year", OB_SHEET, f"D{OB_OTHER_G}"),
        _i("vacancy", "Vacancy (% of gross potential rent)", "years", "The T-12's share, carried forward", OB_SHEET, f"C{OB_PCT_IN['vacancy']}"),
        _i("loss_to_lease", "Loss-to-lease (% of gross potential rent)", "years", "The T-12's share, carried forward", OB_SHEET, f"C{OB_PCT_IN['loss_to_lease']}"),
        _i("concessions", "Concessions (% of gross potential rent)", "years", "The T-12's share, carried forward", OB_SHEET, f"C{OB_PCT_IN['concessions']}"),
        _i("bad_debt", "Bad debt (% of gross potential rent)", "years", "The T-12's share, carried forward", OB_SHEET, f"C{OB_PCT_IN['bad_debt']}"),
        _i("non_revenue_units", "Non-revenue units (% of gross potential rent)", "years", "The T-12's share, carried forward", OB_SHEET, f"C{OB_PCT_IN['non_revenue_units']}"),
    ]),
    ("Expenses", "Your changes to the T-12", [
        _i("expense_growth", "Expense growth", "pct", "Flat, no growth", PF_SHEET, "B7"),
        _i("mgmt_pct", "Management fee (% of income)", "pct", "The T-12's fee, grown", UW_SHEET, "B10"),
        _i("taxes", "Real estate taxes, year 1", "money", "Reassessed from the two lines below, else the T-12's taxes", UW_SHEET, "B11"),
        _i("assess_ratio", "Reassessment: assessed value (% of price)", "pct", "No reassessment", UW_SHEET, "B14"),
        _i("millage", "Reassessment: tax per $1,000 assessed", "num", "No reassessment", UW_SHEET, "B15"),
        _i("insurance", "Insurance, year 1", "money", "The T-12's insurance", UW_SHEET, "B12"),
        _i("reserves", "Replacement reserves (per unit, per year)", "money", "None", UW_SHEET, "B13"),
    ]),
    ("Debt", "The loan is sized at every price from these limits", [
        _i("rate", "Interest rate", "pct", "No loan can be sized on DSCR", UW_SHEET, "B8"),
        _i("amort", "Amortization (years)", "num", "Interest-only", UW_SHEET, "B9"),
        _i("io_years", "Interest-only years", "num", "None", PF_SHEET, f"B{DB + 1}"),
        _i("max_ltv", "Lender max loan-to-value", "pct", "No limit", UW_SHEET, "B40"),
        _i("min_dscr", "Lender min DSCR", "x", "No limit", UW_SHEET, "B41"),
        _i("min_dy", "Lender min debt yield", "pct", "No limit", UW_SHEET, "B42"),
        _i("loan", "Or a fixed loan amount", "money", "Sized from the limits above", UW_SHEET, "B7"),
        _i("loan_fee", "Loan fees (% of loan)", "pct", "None", PF_SHEET, f"B{SU + 1}"),
        _i("fin_costs", "Other financing costs", "money", "None", PF_SHEET, f"B{SU + 2}"),
        _i("spread", "Floating rate: spread over the index", "pct", "Fixed rate", PF_SHEET, f"B{DB + 2}"),
        _i("index", "Floating rate: index by year", "years", "Fixed rate", PF_SHEET, f"C{DB + 3}"),
        _i("cap_strike", "Rate cap strike", "pct", "No cap", PF_SHEET, f"B{DB + 4}"),
        _i("refi_year", "Refinance at the end of year", "num", "No refinance", PF_SHEET, f"B{DB + 5}"),
        _i("refi_loan", "Refinance loan amount", "money", "No refinance", PF_SHEET, f"B{DB + 6}"),
        _i("refi_rate", "Refinance rate", "pct", "0%", PF_SHEET, f"B{DB + 7}"),
        _i("refi_amort", "Refinance amortization (years)", "num", "Interest-only", PF_SHEET, f"B{DB + 8}"),
        _i("refi_cost", "Refinance costs (% of new loan)", "pct", "None", PF_SHEET, f"B{DB + 9}"),
    ]),
    ("Exit and costs", "The sale and what closing takes", [
        _i("hold", "Hold period (years)", "num", "5 years", PF_SHEET, "B12"),
        _i("exit_cap", "Exit cap rate", "pct", "No sale, so no IRR", PF_SHEET, "B8"),
        _i("sell_costs", "Selling costs (% of sale)", "pct", "None", PF_SHEET, "B9"),
        _i("closing_pct", "Closing costs (% of price)", "pct", "None", PF_SHEET, f"B{SU + 5}"),
        _i("closing", "Closing costs ($, on top)", "money", "None", PF_SHEET, "B10"),
        _i("reserves_close", "Working capital at closing", "money", "None", PF_SHEET, f"B{SU + 4}"),
    ]),
    ("Renovations and capital", "Value-add plan", [
        _i("reno_units", "Units renovated, by year", "years", "None", PF_SHEET, f"B{RH + 1}"),
        _i("reno_cost", "Cost per unit", "money", "None", PF_SHEET, f"B{RH + 2}"),
        _i("reno_premium", "Rent premium per unit, per month", "money", "None", PF_SHEET, f"B{RH + 3}"),
        _i("reno_months", "Months of premium in the year it's done", "num", "0: the premium starts the next year", PF_SHEET, f"B{RH + 4}"),
        _i("capex", "Other capital spending, by year", "years", "None", PF_SHEET, "B11"),
        _i("capex_close", "Capital spending paid at closing, on top of the plan", "money", "None", PF_SHEET, f"B{SU + 3}"),
        _i("capex_upfront", "Share of the plan set aside at closing", "pct", "None set aside", PF_SHEET, f"B{CP + 1}"),
        _i("capex_equity", "Share of the rest paid with new equity", "pct", "Paid from the property's cash flow", PF_SHEET, f"B{CP + 2}"),
    ]),
    ("GP / LP split", "Optional", [
        _i("lp_share", "LP share of equity", "pct", "No waterfall", PF_SHEET, f"B{WF + 1}"),
        _i("pref", "Preferred return", "pct", "0%", PF_SHEET, f"B{WF + 2}"),
        _i("promote", "GP promote above the pref", "pct", "0%", PF_SHEET, f"B{WF + 3}"),
        _i("hurdle2", "Second hurdle: LP IRR", "pct", "One tier only", PF_SHEET, f"B{WF + 4}"),
        _i("promote2", "GP promote above it", "pct", "0%", PF_SHEET, f"B{WF + 5}"),
    ]),
]
MONEY_LISTS = {"capex"}
COUNT_LISTS = {"reno_units"}

# Round numbers so a new user can watch the model work in one click. Ours, picked for being round: not market data, not
# a view on any deal. The screen marks each one "placeholder" until it's changed, and so does the workbook's Inputs Log.
STARTER: dict[str, Any] = {
    "gpr_mode": "rent_roll", "ltl_mode": "leases", "income_growth": 0.03, "expense_growth": 0.03, "reserves": 250,
    "rate": 0.06, "amort": 30, "max_ltv": 0.65, "min_dscr": 1.25, "loan_fee": 0.01, "hold": 10, "exit_cap": 0.055, "sell_costs": 0.015,
    "closing_pct": 0.01, "t_lev_irr": 0.13,
}
STARTER_RANGES = {"income_growth": 0.01, "expense_growth": 0.01, "exit_cap": 0.005, "rate": 0.005}  # +/- around the base input
STARTER_SOURCE = "Placeholder we picked for being round. Not market data: replace it with yours"


# ---------------------------------------------------------------- what the engine starts from

def deal_from(report: Report, ctx: Ctx | None = None) -> dict:
    """The forecast's starting numbers, taken from the same place the workbook's tabs take them."""
    if report.t12 is None:
        raise ValueError("The offer needs a T-12: add one (.xlsx, .csv or PDF) and try again.")
    ctx = ctx or build(report).ctx  # type: ignore[attr-defined]
    inc, exp = _os_rows(report.t12)
    val = lambda k: float(ctx.os_vals.get(k, (0.0, 0.0))[0] or 0.0)  # noqa: E731
    rr = report.rent_roll
    metric = {m.name: m.value for _, m in report.metrics}
    leases, no_end = [], 0
    if rr:
        as_of = rr.as_of
        for u in rr.units:
            if u.status != "occupied" or not u.rent or u.market_rent is None:
                continue
            if u.month_to_month:
                end = 0
            elif u.lease_end and as_of:
                end = max(0, (u.lease_end.year - as_of.year) * 12 + u.lease_end.month - as_of.month)
            else:
                end, no_end = 12, no_end + 1
            leases.append([min(end, 132), float(u.rent), float(u.market_rent), bool(u.subsidized)])
    # Leases that reset in the same month behave as one, so the screen can redo this on every keystroke.
    groups: dict[tuple[int, bool], list[float]] = {}
    for end, rent, mkt, sub in leases:
        g = groups.setdefault((end, sub), [0.0, 0.0])
        g[0] += rent
        g[1] += mkt
    market = metric.get("Market rent, all units (monthly)")
    name = next((display_name(p.property_name[0]) for p in (rr, report.t12) if p is not None and p.property_name), None)
    om = report.om
    ask = om.facts.get("price") if om is not None else None  # type: ignore[attr-defined]
    return {
        "property": name, "annual": report.t12.annual, "units": len(rr.units) if rr else None,
        "sqft": metric.get("Total rentable sq ft"), "occupancy": metric.get("Physical occupancy"),
        "income": {k: val(k) for k in inc}, "expenses": {k: val(k) for k in exp},
        "market_rent_monthly": float(market) if market else None,
        "leases": [[end, r, m, sub] for (end, sub), (r, m) in sorted(groups.items())],
        "lease_count": len(leases), "leases_no_end": no_end,
        "ask": {"value": ask.value, "ref": ask.ref} if ask is not None else None,
        "broker": _broker(om),
        "errors": len(report.errors), "warnings": sum(f.severity == "warning" for f in report.flags),
    }


def _broker(om) -> list[dict] | None:
    """The OM's income, expenses and NOI by column, to set next to your forecast."""
    if om is None or "noi" not in om.lines:
        return None
    return [{"column": c, **{k: om.lines[k].values[c][0] if k in om.lines and c in om.lines[k].values else None
                             for k in ("income", "expense", "taxes", "insurance", "noi")}} for c in om.columns]


def check_deal(deal: Any) -> dict:
    """The deal comes back from the browser on every keystroke: make sure it's shaped like ours before using it."""
    try:
        num = lambda v: v is None or (isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) < 1e12)  # noqa: E731
        ok = (isinstance(deal["income"], dict) and isinstance(deal["expenses"], dict) and {"taxes", "insurance"} <= set(deal["expenses"])
              and set(deal["income"]) | set(deal["expenses"]) <= set(CATEGORY_NAMES) and len(deal["leases"]) <= 300
              and all(num(v) and v is not None for d in (deal["income"], deal["expenses"]) for v in d.values())
              and all(num(deal.get(k)) for k in ("units", "market_rent_monthly"))
              and all(len(x) == 4 and isinstance(x[0], int) and 0 <= x[0] <= 132 and num(x[1]) and num(x[2]) for x in deal["leases"]))
    except (KeyError, TypeError, AttributeError):
        ok = False
    if not ok:
        raise InputError("The deal's numbers didn't come through. Press Build my offer again.")
    return deal


# ---------------------------------------------------------------- what your documents say

DOC_KEYS = {"millage": "millage", "premium": "insurance", "rate": "rate", "amort_years": "amort", "max_ltv": "max_ltv", "min_dscr": "min_dscr",
            "min_debt_yield": "min_dy", "io_years": "io_years", "spread": "spread", "fee": "loan_fee", "loan_amount": "loan"}


def suggestions(report: Report, ctx: Ctx) -> list[dict]:
    """[{key, value, source, use}]: use=True can be picked as the input; use=False is context to read, not to fill."""
    out: list[dict] = []
    add = lambda key, value, source, use=True: out.append({"key": key, "value": value, "source": source, "use": use})  # noqa: E731
    for doc in report.docs:
        for k, f in doc.facts.items():
            if k in DOC_KEYS and isinstance(f.value, (int, float)):
                add(DOC_KEYS[k], f.value, f"{doc.title}: {f.ref}" + (f" ({f.note})" if f.note else ""))
        rate, mills = doc.facts.get("tax_rate_pct"), doc.facts.get("millage")
        if rate is not None and mills is None:
            add("millage", rate.value * 1000, f"{doc.title}: {rate.ref} ({rate.value:.4%} x 1,000)")
        a, m = doc.facts.get("assessed_value"), doc.facts.get("market_value")
        if a is not None and m is not None and m.value:
            add("assess_ratio", round(a.value / m.value, 6), f"{doc.title}: assessed / market value ({a.ref}, {m.ref}). Assumes the county reassesses to your price")
        t = doc.facts.get("total_tax")
        if t is not None:
            add("taxes", t.value, f"{doc.title}: {t.ref}. The current owner's bill, before any reassessment")
    v = ctx.os_vals
    fee, income = v.get("management_fee", (0.0, 0))[0], v["income"][0]
    A = report.t12.annual if report.t12 else "T-12"
    if fee and income:
        add("mgmt_pct", round(fee / income, 6), f"The {A}'s own fee / total income")
    prem = getattr(ctx, "reno_cache", None)
    if isinstance(prem, (int, float)):
        add("reno_premium", round(prem, 2), "Your rent roll: renovated vs classic, occupied units, same bedrooms (Unit Mix)")
    if report.rent_roll:
        left = sum(u.finish == "Classic" for u in report.rent_roll.units)
        if left:
            add("reno_units", left, f"{left} classic units left on your rent roll", False)
    mk = report.market
    if mk is not None:
        for sid, name in (("DGS10", "10-year Treasury"), ("DGS5", "5-year Treasury")):
            f = mk.get(f"fred.{sid}")
            if f is not None and isinstance(f.value, (int, float)):
                add("rate", f.value, f"{name} on {f.vintage} (FRED). Add your lender's spread", False)
        mf = mk.file
        if mf is not None:
            for rows, what in ((mf.history, "actual"), (mf.forecasts, "forecast by your data vendor, not us")):
                for fld in ("eff_rent_growth", "rent_growth"):
                    row = next((r for r in reversed(rows) if fld in r.values), None)
                    if row is not None:
                        val, ref = row.values[fld]
                        add("income_growth", val, f"{mf.geography[0] + ', ' if mf.geography else ''}{row.period} {what} ({mf.name} {ref})")
                        break
            row = next((r for r in reversed(mf.history) if "vacancy" in r.values), None)
            if row is not None:
                add("vacancy", row.values["vacancy"][0], f"Market vacancy, {row.period} ({mf.name} {row.values['vacancy'][1]})", False)
    return out


def market_context(report: Report) -> dict | None:
    """The public market figures to read next to your inputs, each with its area, date and source."""
    mk = report.market
    if mk is None:
        return None
    first = [f"acs.{scope}.{k}" for k in ("rent", "income") for scope in ("tract", "county", "county_early")] + ["acs.county.pop", "acs.county_early.pop"]
    show = [f for f in (*(mk.get(k) for k in first), *(f for f in mk.facts if f.section in ("Rents", "Jobs", "New supply", "Rates")))
            if f is not None and isinstance(f.value, (int, float))]
    fmt = lambda f: f"{f.value:.2%}" if "%" in f.fmt else f"{'$' if '$' in f.fmt else ''}{f.value:,.0f}"  # noqa: E731
    return {"facts": [{"section": f.section, "label": f.label, "text": fmt(f), "where": f.geography, "when": f.vintage, "source": f.source} for f in show],
            "missing": [{"what": a, "why": b} for a, b in mk.missing]}


def start(report: Report) -> dict:
    """Everything the offer screen needs once, from the files. After this it only sends `deal` and `inputs`."""
    ctx = build(report).ctx  # type: ignore[attr-defined]
    deal = deal_from(report, ctx)
    out = {"deal": deal, "suggestions": suggestions(report, ctx), "market": market_context(report), "form": form(report), "starter": starter(deal),
           "flags": [{"severity": f.severity, "message": f.message, "ref": f.ref} for f in report.flags if f.severity == "error"][:20]}
    return out


def starter(deal: dict) -> dict:
    s = dict(STARTER)
    if not deal["market_rent_monthly"] or not deal["leases"]:
        s.pop("gpr_mode"), s.pop("ltl_mode")
    return {"inputs": s, "ranges": STARTER_RANGES, "source": STARTER_SOURCE}


def form(report: Report) -> dict:
    exp = _os_rows(report.t12)[1]
    groups = [{"title": t, "note": n, "items": [{"key": i.key, "label": i.label, "kind": i.kind, "blank": i.blank,
                                                "unit": "money" if i.key in MONEY_LISTS else "num" if i.key in COUNT_LISTS else "pct" if i.kind == "years" else i.kind,
                                                "n": LISTS.get(i.key, 1), "from": 2 if i.key in ("rent_growth", "other_growth") else 1} for i in items]}
              for t, n, items in GROUPS]
    groups[1]["lines"] = [{"key": f"growth.{k}", "label": CATEGORY_NAMES[k]} for k in exp]
    return {"groups": groups, "targets": [{"key": k, "label": a, "how": h, "kind": kind} for k, (a, h, kind) in TARGETS.items()],
            "drivers": [{"key": k, "label": d[0], "step": d[1]} for k, d in DRIVERS.items()],
            "names": {k: n for k, n in CATEGORY_NAMES.items()}}


# ---------------------------------------------------------------- the screen's numbers

def round_down(offer: float) -> float:
    return float(int(offer / 1000) * 1000)


def run(deal: dict, raw_inputs: dict, price: float | None = None, full: bool = True) -> dict:
    """The offer, the forecast at it (or at `price`), and what moves it."""
    inp = clean_inputs(raw_inputs, tuple(deal["expenses"]))
    p = project(deal, inp)
    s = solve(inp, p)
    offer = s["offer"]
    at = price if price else (round_down(offer) if offer else None)
    ask = (deal.get("ask") or {}).get("value")
    r = returns_at(deal, inp, p, at, months=True) if at else None
    lines = {k: v for k, v in p.lines.items() if k != "taxes"}
    lines["taxes"] = r["taxes"] if r else p.lines["taxes"]
    idx = rent_index(inp)
    out: dict[str, Any] = {
        "offer": offer, "rounded": round_down(offer) if offer else None, "binding": s["binding"], "targets": s["rows"], "limits": s["limits"],
        "at": at, "returns": r, "hold": p.hold, "added_rent": p.added_rent, "reserves": p.reserves, "capex": p.capex, "basis": inp.get("irr_basis", "yearly"),
        "funding": {"set_aside": p.capex_set, "equity": p.capex_eq, "cash": p.capex_cash, "at_closing": inp.get("capex_close") or 0.0}, "lines": lines,
        "price_taxes": p.tax_slope[0] > 0, "noi": r["noi"] if r else p.noi, "ask": ask,
        "ask_returns": returns_at(deal, inp, p, ask) if ask else None,
        "lease_loss": lease_loss(deal, idx), "now": {d: driver_value(deal, inp, d) for d in DRIVERS},
        "checks": checks(deal, inp, p, r),
    }
    if full and at:
        out["funding_versions"], out["payment_versions"] = funding_versions(deal, inp, at), payment_versions(deal, inp, at)
    if full and offer:
        out["movers"] = movers(deal, inp, s)
        out["grid"] = grid(deal, inp)
        out["holds"] = by_hold(deal, inp, at)
        target = price or ask
        out["believe"] = {"price": target, "rows": believe(deal, inp, target, s)} if target and target > offer else None
    return out


def checks(deal: dict, inp: dict, p, r: dict | None) -> list[dict]:
    """What a careful reader would ask before the offer goes out. [{level, text}]: "stop" = don't rely on the number yet,
    "look" = a judgment call to make on purpose. Each one states a fact about these inputs; none changes a number."""
    out: list[dict] = []
    stop, look = (lambda t: out.append({"level": "stop", "text": t})), (lambda t: out.append({"level": "look", "text": t}))
    H, A = p.hold, deal.get("annual") or "T-12"
    if deal.get("errors"):
        stop(f"{deal['errors']} error(s) in your files: something doesn't tie out. Go back to the review and look at the Flags.")
    if A != "T-12":
        look(f"The statement is shorter than 12 months, so everything starts from {A} numbers.")
    for v, what in ((deal["income"].get("unmapped_income"), "income"), (deal["expenses"].get("unmapped_expense"), "expense")):
        if v:
            look(f"${v:,.0f} of {A} {what} isn't mapped to a category and is counted every year. If it was one-time, set that on the review and build again.")
    if inp.get("taxes") is None and not (inp.get("assess_ratio") and inp.get("millage")):
        look("Taxes are the seller's, grown. If the county reassesses at the sale, year 1 is higher and this offer is too high. Type the reassessment lines or a tax figure.")
    if inp.get("insurance") is None:
        look(f"Insurance is the {A}'s, not a quote for you.")
    if not inp.get("reserves"):
        look("No replacement reserves. Most lenders underwrite them.")
    floor = current()["agency_min_vacancy_collection_loss"]
    gpr = p.lines["gpr"][0]
    lost = -(p.lines.get("vacancy", [0.0])[0] + p.lines.get("bad_debt", [0.0])[0]) / gpr if gpr else None
    if floor is not None and lost is not None and lost < floor:
        look(f"Year 1 vacancy plus bad debt is {lost:.1%} of rent, under the {floor:.0%} floor agency lenders use (cited on the Sources tab).")
    rr12, t12 = (deal.get("market_rent_monthly") or 0.0) * 12, deal["income"].get("gpr", 0.0)
    if rr12 and t12 and abs(rr12 / t12 - 1) > (current()["recon_gpr_tolerance"] or 1):
        used = {"rent_roll": "the rent roll's", "typed": "the one you typed"}.get(inp.get("gpr_mode", "typed" if inp.get("gpr") else "t12"), f"the {A}'s")
        look(f"The rent roll's market rent x 12 is ${rr12:,.0f} and the {A}'s gross potential rent is ${t12:,.0f} ({rr12 / t12 - 1:+.1%}). Year 1 starts from {used}.")
    if inp.get("ltl_mode") == "leases" and deal.get("leases_no_end"):
        look(f"{deal['leases_no_end']} lease(s) print no end date and are taken to reset after 12 months.")
    ig, eg = inp.get("income_growth") or 0.0, inp.get("expense_growth") or 0.0
    if ig > eg:
        look(f"Income grows faster than expenses every year ({ig:.2%} vs {eg:.2%}), so margins widen for {H} years.")
    if r is None:
        return out
    if inp.get("exit_cap") and r["cap"] and inp["exit_cap"] < r["cap"]:
        look(f"Your exit cap ({inp['exit_cap']:.2%}) is below the going-in cap at this price ({r['cap']:.2%}). You're counting on the next buyer paying up.")
    if r["loan"] and r["price"] and r["loan"] >= r["price"]:
        stop("The loan is bigger than the price. Add a loan-to-value limit.")
    elif r["loan"] and r["cap"] and p.rates[0] > 0 and r["cap"] < p.rates[0]:
        look(f"Negative leverage on day one: the going-in cap ({r['cap']:.2%}) is below the interest rate ({p.rates[0]:.2%}). The return leans on growth and the sale.")
    short = r["months"]["short"] if r.get("months") else None
    if short and short["months"]:
        n, capex = short["months"], sum(p.capex_cash) > 0
        look(f"Cash flow falls short in {n} month{'s' if n > 1 else ''}, ${short['total']:,.0f} in all (worst: ${short['worst']:,.0f} in month {short['worst_month']}). "
             + ("It has to cover debt service and the capital spending you asked it to pay for. Set more aside at closing or use new equity, or plan who funds those months."
                if capex else "The shortfall is counted as new equity, but someone has to fund it."))
    if r["loan"] and inp.get("spread") is not None:
        ix = inp.get("index") or [None] * MAX_HOLD
        gone = [y + 1 for y in range(H) if ix[y] is None and not (p.refi and y + 1 > p.refi)]
        if gone:
            look(f"Floating rate, but no index is typed for year{'s' if len(gone) > 1 else ''} {', '.join(map(str, gone))}. Those years use the {p.rates[gone[0] - 1]:.2%} rate you typed instead.")
        elif inp.get("cap_strike") is None:
            look("Floating rate with no rate cap, so nothing limits the interest if the index rises past what you typed.")
    if inp.get("exit_cap") and r["profit"] and r["profit"] > 0:
        sale = r["levered"][H] - r["cash_after_debt"][H - 1]
        back = sum(r["levered"][1:H + 1])
        if back > 0 and sale / back > 0.75:
            look(f"{sale / back:.0%} of the cash that comes back is from the sale in year {H}, so the exit cap and the last year's NOI carry this offer.")
    return out


def ranges(deal: dict, raw_inputs: dict, rng: dict, price: float | None = None) -> dict:
    return range_test(deal, clean_inputs(raw_inputs, tuple(deal["expenses"])), rng, price)


# ---------------------------------------------------------------- the workbook with your inputs in it

class DoesNotTie(RuntimeError):
    """The engine and the workbook's own formulas disagree. Never expected; the download stops rather than guess."""


def items() -> dict[str, Item]:
    return {i.key: i for _, _, its in GROUPS for i in its}


def fill(book, report: Report, deal: dict, inp: dict, price: float | None, sized: bool) -> set[tuple[str, str]]:
    """Type the inputs into the yellow cells. Returns the cells changed. sized = your lender's limits set the loan."""
    from .monthly_tab import LTL_IN
    from .offer_tab import BASIS, GRD, OFFER_SHEET, T_ROW, YOC_YEAR

    changed: set[tuple[str, str]] = set()

    def put(sheet: str, cell: str, v: Any) -> None:
        book.wb[sheet][cell] = v
        changed.add((sheet, cell))

    for k, it in items().items():
        v = inp.get(k)
        if v is None or (k == "loan" and sized):
            continue
        if isinstance(v, list):
            col, row = ord(it.cell[0]) - 64, it.cell[1:]
            for n, x in enumerate(v):
                if x is not None:
                    put(it.sheet, f"{get_column_letter(col + n)}{row}", x)
        else:
            put(it.sheet, it.cell, v)
    for j, k in enumerate(_os_rows(report.t12)[1]):
        if inp.get(f"growth.{k}") is not None:
            put(OB_SHEET, f"B{OB_EXP_HEAD + 1 + j}", inp[f"growth.{k}"])
    if inp.get("gpr_mode") == "rent_roll":
        put(OB_SHEET, f"C{OB_GPR_IN}", f"=C{OB_REF}")
    elif inp.get("gpr_mode", "typed") == "typed" and inp.get("gpr"):
        put(OB_SHEET, f"C{OB_GPR_IN}", inp["gpr"])
    if inp.get("ltl_mode") == "leases":
        for n, x in enumerate(lease_loss(deal, rent_index(inp)) or []):
            put(OB_SHEET, f"{get_column_letter(3 + n)}{OB_PCT_IN['loss_to_lease']}", x)
        for n, x in enumerate((lease_loss_months(deal, rent_index(inp)) or [])[:12 * MAX_HOLD]):
            put(MC_SHEET, f"{get_column_letter(3 + n)}{LTL_IN}", x)
    if inp.get("irr_basis") == "monthly":
        put(OFFER_SHEET, f"B{BASIS}", "Monthly")
    for k in TARGETS:
        if inp.get(k) is not None:
            put(OFFER_SHEET, f"B{T_ROW[k]}", inp[k])
    if inp.get("yoc_year"):
        put(OFFER_SHEET, f"B{YOC_YEAR}", inp["yoc_year"])
    if price:
        put(UW_SHEET, "B6", price)
        if sized:
            put(UW_SHEET, "B7", '=IF(B46="",0,MAX(0,B46))')  # the loan follows the price: the most your lender's limits allow
    # Steps between columns in the tables; they set what's displayed, not what's assumed.
    if inp.get("exit_cap"):
        put(PF_SHEET, f"B{SN + 1}", 0.0025)
        if price:
            put(PF_SHEET, f"B{GR + 1}", max(25_000, round(price * 0.025 / 25_000) * 25_000)), put(PF_SHEET, f"B{GR + 2}", 0.0025)
        if inp.get("t_lev_irr"):
            put(OFFER_SHEET, f"B{GRD + 1}", 0.01), put(OFFER_SHEET, f"B{GRD + 2}", 0.0025)
    return changed


def input_rows(inp: dict, deal: dict) -> list[tuple[str, str, Any, str, str]]:
    """(key, label, value, format kind, cell) for every input in use, in screen order."""
    from .offer_tab import BASIS, OFFER_SHEET, T_ROW

    out: list[tuple[str, str, Any, str, str]] = []
    if inp.get("gpr_mode") and inp["gpr_mode"] != "t12":
        rr = inp["gpr_mode"] == "rent_roll"
        out.append(("gpr_mode", "Year-1 gross potential rent" + (": rent roll market rent x 12" if rr else ""),
                    (deal["market_rent_monthly"] or 0) * 12 if rr else inp.get("gpr"), "money", f"{OB_SHEET} C{OB_GPR_IN}"))
    for k, (label, _, kind) in TARGETS.items():
        if inp.get(k) is not None:
            out.append((k, f"Return target: {label}", inp[k], kind, f"{OFFER_SHEET} B{T_ROW[k]}"))
    if inp.get("irr_basis") == "monthly":
        out.append(("irr_basis", "IRR targets measured on", "Monthly cash flows", "text", f"{OFFER_SHEET} B{BASIS}"))
    for k, it in items().items():
        v = inp.get(k)
        if k == "loss_to_lease" and inp.get("ltl_mode") == "leases":
            v = lease_loss(deal, rent_index(inp))
        if v is None:
            continue
        unit = "money" if k in MONEY_LISTS else "num" if k in COUNT_LISTS else "pct" if it.kind == "years" else it.kind
        out.append((k, it.label, v, unit, f"{it.sheet} {it.cell}"))
    for k in deal["expenses"]:
        if inp.get(f"growth.{k}") is not None:
            out.append((f"growth.{k}", f"{CATEGORY_NAMES[k]}: growth per year", inp[f"growth.{k}"], "pct", f"{OB_SHEET} column B"))
    return out


LOG_SHEET = "Inputs Log"


def _log_tab(book, ctx: Ctx, deal: dict, inp: dict, sources: dict[str, str], price: float | None, how_price: str) -> None:
    """Every input the app typed for you, its value, its cell and where it came from."""
    ws = book.sheet(LOG_SHEET, grid=False)
    _title_block(book, ws, ctx, "Inputs log (what was typed into the yellow cells, and where each one came from)", 4)
    ws.cell(row=5, column=1, value="As of this download. If you change a yellow cell later, this list doesn't follow it. An input that isn't listed was left blank.").font = _font(GREY, italic=True)
    _header_row(ws, 6, ["Input", "Value", "Cell it went in", "Where it came from"], {1, 3, 4})
    fm = {"pct": "0.00%", "money": "#,##0", "num": "0.###", "x": '0.00"x"', "text": "General"}
    r = 7
    rows = ([("price", "Purchase price", price, "money", f"{UW_SHEET} B6")] if price else []) + input_rows(inp, deal)
    for k, label, v, kind, cell in rows:
        src = how_price if k == "price" else sources.get(k, "Typed by you")
        if k == "gpr_mode" and inp["gpr_mode"] == "rent_roll":
            src = "Rent roll: market rent, all units, x 12 (the manager's market rents)"
        if k == "loss_to_lease" and inp.get("ltl_mode") == "leases":
            src = (f"Worked out from {deal['lease_count']} leases on the rent roll: each pays its in-place rent until it ends, then resets to that month's market rent for 12 months"
                   + (f". {deal['leases_no_end']} with no end date printed are taken to reset after 12 months" if deal["leases_no_end"] else ""))
        vals = v if isinstance(v, list) else [v]
        first = 2 if k in ("rent_growth", "other_growth") else 1
        for n, x in enumerate(vals):
            if x is None:
                continue
            ws.cell(row=r, column=1, value=label + (f", year {n + first}" if isinstance(v, list) else "")).font = _font()
            book.value(ws, r, 2, x, fm[kind])
            ws.cell(row=r, column=3, value=cell if n == 0 else f"{cell.rsplit(' ', 1)[0]}, same row").font = _font(GREY)
            ws.cell(row=r, column=4, value=src).font = _font("B91C1C" if src == STARTER_SOURCE else GREY)
            r += 1
    starters = sum(sources.get(k) == STARTER_SOURCE for k, *_ in rows)
    if starters:
        ws.cell(row=r + 1, column=1, value=f"{starters} input(s) in red are placeholders nobody has replaced yet. The offer isn't one you can use until they are.").font = _font("B91C1C", True)
    ws.freeze_panes = "A7"
    _widths(ws, [52, 16, 30, 100])
    _print_setup(ws)


def to_offer_workbook(report: Report, raw_inputs: dict, price: float | None = None, sources: dict[str, str] | None = None) -> bytes:
    """The full workbook with your inputs typed in and every result stored, at your price (blank = the offer, rounded
    down to $1,000). Stops if the workbook's formulas and the engine don't agree."""
    from .calc import Calc

    book = build(report)
    ctx: Ctx = book.ctx  # type: ignore[attr-defined]
    deal = deal_from(report, ctx)
    inp = clean_inputs(raw_inputs, tuple(deal["expenses"]))
    p = project(deal, inp)
    s = solve(inp, p)
    how = "Typed by you"
    if not price and s["offer"]:
        price, how = round_down(s["offer"]), "The Offer Price tab: the most that hits every target, rounded down to $1,000"
    changed = fill(book, report, deal, inp, price, bool(set(s["limits"]) - {"Your loan amount"}))
    _log_tab(book, ctx, deal, inp, sources or {}, price, how)
    if changed:
        Calc(book).recalc(changed)
        _must_tie(book, s, returns_at(deal, inp, p, price, months=True) if price else None, p)
    order = [ws.title for ws in book.wb.worksheets if ws.title != LOG_SHEET]
    order.insert(order.index("Offer Price") + 1, LOG_SHEET)
    book.wb._sheets.sort(key=lambda ws: order.index(ws.title))
    return book.save()


def _must_tie(book, s: dict, r: dict | None, p) -> None:
    from .monthly_tab import TIE
    from .offer_tab import A_OFFER, OFFER_SHEET, T_ROW

    off, pf = book.cache[OFFER_SHEET], book.cache[PF_SHEET]
    pairs: list[tuple[str, Any, Any, float]] = [("max offer", off.get(f"B{A_OFFER}"), s["offer"], 1.0)]
    pairs += [(t["label"] + " price", off.get(f"C{T_ROW[t['key']]}"), t["price"], 1.0) for t in s["rows"]]
    if r:
        pairs += [("levered IRR", pf.get("B33"), r["lev_irr"], 1e-6), ("unlevered IRR", pf.get("B32"), r["unlev_irr"], 1e-6),
                  ("equity multiple", pf.get("B34"), r["em"], 1e-6), ("sale price", pf.get("B24"), r["sale_price"], 1.0)]
        mc, mo = book.cache[MC_SHEET], r["months"]
        pairs += [("monthly levered IRR", mc.get("B7"), r["lev_irr_monthly"], 1e-6), ("monthly unlevered IRR", mc.get("B8"), r["unlev_irr_monthly"], 1e-6),
                  ("new equity for capital spending", mc.get("B10"), r["equity_called"], 1.0), ("months short", mc.get("B12"), mo["short"]["months"], 0.5),
                  ("cash short", mc.get("B13"), mo["short"]["total"], 1.0)]
        if r["lev_irr"] is not None:
            pairs.append(("peak equity", mc.get("B11"), mo["peak_equity"], 1.0))
        if mc.get(f"B{TIE + 3}") != "OK":
            raise DoesNotTie("The monthly cash flows don't add up to the yearly ones, so no workbook was made. This is a bug in the tool, not your inputs: please report which inputs you used.")
        pairs += [(f"year {y + 1} NOI", pf.get(f"{get_column_letter(3 + y)}16"), r["noi"][y], 1.0) for y in range(MAX_HOLD + 1)]
        pairs += [(f"year {y} levered cash flow", pf.get(f"{get_column_letter(2 + y)}31"), r["levered"][y], 1.0) for y in range(p.hold + 1)
                  if r["lev_irr"] is not None]
    for what, a, b, tol in pairs:
        a = None if isinstance(a, str) else a
        if (a is None) != (b is None) or (a is not None and abs(a - b) > tol):
            raise DoesNotTie(f"Our two calculations of {what} don't match (workbook {a}, engine {b}), so no workbook was made. "
                             "This is a bug in the tool, not your inputs: please report which inputs you used.")


# ---------------------------------------------------------------- an inputs file, for the command line

def inputs_csv(inp: dict | None = None) -> str:
    """key,value,what it is,blank means. A yearly list is separated by spaces, with - for a year left blank."""
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(["key", "value", "what it is", "blank means"])
    show = lambda v: "" if v is None else " ".join("-" if x is None else f"{x:g}" for x in v) if isinstance(v, list) else v if isinstance(v, str) else f"{v:.10g}"  # noqa: E731
    inp = inp or {}
    w.writerow(["price", show(inp.get("price")), "Purchase price to run", "The offer, rounded down to $1,000"])
    for k, (label, how, _) in TARGETS.items():
        w.writerow([k, show(inp.get(k)), f"Return target: {label}. {how}", "Not a target"])
    w.writerow(["irr_basis", inp.get("irr_basis", ""), "What the IRR targets are measured on: yearly or monthly cash flows", "yearly"])
    w.writerow(["yoc_year", show(inp.get("yoc_year")), "Year the yield on cost is measured in", "1"])
    w.writerow(["gpr_mode", inp.get("gpr_mode", ""), "Year-1 rent: t12, rent_roll (market rent x 12) or typed", "t12"])
    w.writerow(["gpr", show(inp.get("gpr")), "Gross potential rent, year 1, when gpr_mode is typed", "Not used"])
    w.writerow(["ltl_mode", inp.get("ltl_mode", ""), "Loss-to-lease: typed, or leases (worked out lease by lease from the rent roll)", "typed"])
    for _, _, its in GROUPS:
        for i in its:
            w.writerow([i.key, show(inp.get(i.key)), i.label, i.blank])
    for k, n in CATEGORY_NAMES.items():
        if f"growth.{k}" in inp:
            w.writerow([f"growth.{k}", show(inp[f"growth.{k}"]), f"{n}: growth per year", "The expense growth"])
    return buf.getvalue()


def load_inputs(data: bytes | str) -> dict[str, Any]:
    text = data.decode("utf-8-sig") if isinstance(data, bytes) else data
    rows = csv.DictReader(io.StringIO(text))
    if not rows.fieldnames or not {"key", "value"} <= {(f or "").strip().lower() for f in rows.fieldnames}:
        raise ValueError("An inputs file needs a header row with key,value (see --export-inputs).")
    out: dict[str, Any] = {}

    def num(s: str, key: str) -> float:
        pct = s.endswith("%")
        try:
            v = float(s.rstrip("%x").replace(",", "").replace("$", ""))
        except ValueError:
            raise ValueError(f"Inputs file: '{s}' for {key} isn't a number.") from None
        return v / 100 if pct else v

    for row in rows:
        row = {(k or "").strip().lower(): (v or "").strip() for k, v in row.items() if isinstance(v, str)}
        k, v = row.get("key", ""), row.get("value", "")
        if not k or k.startswith("#") or not v:
            continue
        if k in LISTS:
            out[k] = [None if x == "-" else num(x, k) for x in v.split()]
        else:
            out[k] = v if k in MODES else num(v, k)
    return out


def offer_text(report: Report, raw_inputs: dict, price: float | None = None) -> str:
    """The offer in a few lines, for the command line."""
    o = run(deal_from(report), raw_inputs, price, full=False)
    if not o["targets"]:
        return "No return target typed, so no offer. Add one (such as t_lev_irr) to your inputs file."
    out = []
    if o["offer"]:
        b = next(t for t in o["targets"] if t["key"] == o["binding"])
        out.append(f"Offer: ${o['rounded']:,.0f}, the most that hits every target. Set by: {b['label']}. Loan ${b['loan']:,.0f}" + (f" ({b['limit']})." if b["limit"] else "."))
        if o["ask"]:
            out.append(f"Asking price ${o['ask']:,.0f}: the offer is {abs(o['offer'] / o['ask'] - 1):.1%} {'below' if o['offer'] < o['ask'] else 'above'} it.")
    else:
        out.append("No offer yet:")
    out += [f"  {t['label']}: " + (f"up to ${t['price']:,.0f}" if t["price"] else t["why"]) for t in o["targets"]]
    return "\n".join(out + [f"  Check: {c['text']}" for c in o["checks"]])
