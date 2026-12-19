"""The portfolio workbook's "Rent Roll Analytics" tab: the rent roll analytics an analyst compares across properties.

One column per property and a Portfolio column, like the Portfolio tab. Each property's figure is a formula over its
own "P# Rent Roll" tab (the extra columns this needs are added at the right of that tab, so nothing else moves);
the Portfolio column adds up the dollars and counts and works its percentages out from those sums, never by
averaging percentages. A property whose rent roll doesn't show what a row needs is blank there, and a Portfolio
percentage that would leave such a property out is blank too, with the reason in the last column.

The single-property analytics (by floorplan, by month) are in each property's own workbook.
"""

from __future__ import annotations

from datetime import date, timedelta
from typing import Any, Callable

from openpyxl.utils import get_column_letter

from .workbook import BLACK, GREY, MONEY, NAVY, PCT, TOTAL_BORDER, Book, _font, _header_row, _widths

SHEET = "Rent Roll Analytics"
RECENT_DAYS = 90
NEAR_DAYS = 90
TOP_K = 5
PCT_DIFF = '+0.0%;-0.0%;0.0%'
# Extra columns on each P# Rent Roll tab (after "Source row" in H), field -> (column, header)
EXTRA = {"lease_start": ("I", "Lease start"), "mtm": ("J", "Month-to-month"), "state": ("K", "Notice / pre-lease"),
         "kind": ("L", "New / renewal"), "prior": ("M", "Prior rent"), "conc": ("N", "Concession (monthly)"), "bal": ("O", "Balance owed")}

LABELS = {
    "asof": "Rent roll as of",
    "units": "Units",
    "ip": "In-place rent, occupied units (monthly)",
    "leased_n": "Leased units (occupied - notice + pre-leased)",
    "leased": "Leased %",
    "rec_n": f"Leases started in the last {RECENT_DAYS} days",
    "rec_rent": "  In-place rent of those with a market rent (monthly)",
    "rec_mkt": "  Their market rent (monthly)",
    "rec_vs": "Recent leases vs their market rent",
    "tr_rent": "  Recent leases with a prior rent: in-place rent (monthly)",
    "tr_prior": "  Their prior rent (monthly)",
    "tr": "Trade-out vs prior lease, recent leases",
    "mtm": "Rent month-to-month or past lease end (monthly)",
    "mtm_pct": "Rent month-to-month or past lease end (% of in-place)",
    "near": f"Rent rolling in the next {NEAR_DAYS} days, incl. month-to-month (monthly)",
    "near_pct": f"Rent rolling in the next {NEAR_DAYS} days, incl. month-to-month (% of in-place)",
    "exp12": "Rent on leases ending in the next 12 months (monthly)",
    "exp12_pct": "% of in-place rent expiring in the next 12 months",
    "conc": "Concessions, occupied units (monthly)",
    "burn": "Concessions burning off in the next 12 months (monthly)",
    "burn_pct": "Concessions burning off in the next 12 months (% of concessions)",
    "owed": "Balances owed (rent roll)",
    "top": f"Top {TOP_K} balances (rent roll)",
    "top_pct": f"Top {TOP_K} balances, share of all owed",
}
FMT = {"asof": "yyyy-mm-dd", "units": "#,##0", "leased_n": "#,##0", "rec_n": "#,##0", "leased": PCT, "rec_vs": PCT_DIFF, "tr": PCT_DIFF,
       "mtm_pct": PCT, "near_pct": PCT, "exp12_pct": PCT, "burn_pct": PCT, "top_pct": PCT}
# percentage rows: (numerator row, denominator row, minus one)
RATIOS = {"leased": ("leased_n", "units", False), "rec_vs": ("rec_rent", "rec_mkt", True), "tr": ("tr_rent", "tr_prior", True),
          "mtm_pct": ("mtm", "ip", False), "near_pct": ("near", "ip", False), "exp12_pct": ("exp12", "ip", False),
          "burn_pct": ("burn", "conc", False), "top_pct": ("top", "owed", False)}
HOW = {
    "asof": "From each rent roll (the formulas below count from it)",
    "leased_n": "Blank where the status column doesn't say notice or pre-leased",
    "rec_n": f"Occupied units with a rent whose lease started in the {RECENT_DAYS} days to the as-of date",
    "tr_rent": "Blank where the rent roll prints no prior rent",
    "mtm": "Leases marked month-to-month, or whose end date is before the as-of date",
    "near": f"Month-to-month + holdover + leases ending within {NEAR_DAYS} days",
    "exp12": "Leases ending from the as-of date to the end of the 11th month after it (not month-to-month)",
    "conc": "Blank where the rent roll has no concessions",
    "burn": "Concessions on leases month-to-month, past their end, or ending within 12 months (assumes a concession runs to lease end)",
    "owed": "Blank where the rent roll has no balance column",
    "top": f"The {TOP_K} largest balances at each property",
}


def _first(asof: str, k: int) -> str:
    return f"DATE(YEAR({asof}),MONTH({asof})+{k},1)"


def _add_months(d: date, k: int) -> date:
    y, m = divmod(d.month - 1 + k, 12)
    return date(d.year + y, m + 1, 1)


def extra_values(u) -> dict[str, Any]:
    """The values written in the extra P# Rent Roll columns for one unit."""
    return {"lease_start": u.lease_start, "mtm": "Yes" if u.month_to_month else None, "state": u.lease_state or None,
            "kind": u.lease_kind or None, "prior": u.prior_rent, "conc": u.concession, "bal": u.balance}


def _has(x, field: str) -> bool:
    rr = x.p.report.rent_roll
    cols = rr.columns if rr else {}
    if field == "state":
        return "status" in cols and any(u.lease_state for u in x.units)
    if field == "prior":
        return "prior_rent" in cols
    if field == "conc":
        return any(u.concession for u in x.units if u.status == "occupied")
    if field == "bal":
        return "balance" in cols
    if field == "start":
        return "lease_start" in cols and any(u.lease_start for u in x.units)
    if field == "end":
        return "lease_end" in cols or any(u.month_to_month for u in x.units)
    raise KeyError(field)


def _property_cells(x, asof: str) -> dict[str, tuple[str, Any] | None]:
    """key -> (formula, value) for one property, or None where its rent roll doesn't show it."""
    rr = x.p.report.rent_roll
    a: date | None = rr.as_of if rr else None
    if not rr or not x.units:
        return {}
    col = lambda c: x.rr(c)  # noqa: E731
    U, B, E, F, G = col("A"), col("B"), col("E"), col("F"), col("G")
    LS, MT, ST, PR, K, BL = (col(EXTRA[k][0]) for k in ("lease_start", "mtm", "state", "prior", "conc", "bal"))
    us = x.units
    occ = lambda u: u.status == "occupied"  # noqa: E731
    paid = lambda u: occ(u) and bool(u.rent)  # noqa: E731
    OCC, PAID = f'({B}="Occupied")', f'({B}="Occupied")*({F}<>0)'
    out: dict[str, tuple[str, Any] | None] = {}

    def sp(mask: str, rng: str | None, pred: Callable, get: Callable | None = None) -> tuple[str, Any]:
        f = f"SUMPRODUCT({mask},{rng})" if rng else f"SUMPRODUCT({mask})"
        v = sum((get(u) if get else 1) for u in us if pred(u))
        return f, v

    out["units"] = (f'COUNTA({U})', len(us))
    out["ip"] = sp(PAID, F, paid, lambda u: u.rent)
    if _has(x, "state"):
        no = sum(1 for u in us if u.lease_state == "Notice")
        pre = sum(1 for u in us if u.lease_state == "Pre-leased")
        out["leased_n"] = (f'COUNTIF({B},"Occupied")-COUNTIF({ST},"Notice")+COUNTIF({ST},"Pre-leased")', sum(1 for u in us if occ(u)) - no + pre)
    if a and _has(x, "start"):
        lo = a - timedelta(days=RECENT_DAYS)
        rec_m = f"{PAID}*({LS}>{asof}-{RECENT_DAYS})*({LS}<={asof})"
        rec = lambda u: paid(u) and u.lease_start is not None and lo < u.lease_start <= a  # noqa: E731
        out["rec_n"] = sp(rec_m, None, rec)
        out["rec_rent"] = sp(f"{rec_m}*({E}<>0)", F, lambda u: rec(u) and bool(u.market_rent), lambda u: u.rent)
        out["rec_mkt"] = sp(f"{rec_m}*({E}<>0)", E, lambda u: rec(u) and bool(u.market_rent), lambda u: u.market_rent)
        if _has(x, "prior"):
            out["tr_rent"] = sp(f"{rec_m}*({PR}>0)", F, lambda u: rec(u) and (u.prior_rent or 0) > 0, lambda u: u.rent)
            out["tr_prior"] = sp(f"{rec_m}*({PR}>0)", PR, lambda u: rec(u) and (u.prior_rent or 0) > 0, lambda u: u.prior_rent)
    if a and _has(x, "end"):
        late_m = f'((({MT}="Yes")+({MT}<>"Yes")*({G}<>"")*({G}<{asof}))>0)'
        late = lambda u: u.month_to_month or (u.lease_end is not None and u.lease_end < a)  # noqa: E731
        live_m = f'({MT}<>"Yes")'
        twelve = _add_months(a, 12)
        exp_m = f"{OCC}*{live_m}*({G}>={asof})*({G}<{_first(asof, 12)})"
        exp = lambda u: occ(u) and not u.month_to_month and u.lease_end is not None and a <= u.lease_end < twelve  # noqa: E731
        near = a + timedelta(days=NEAR_DAYS)
        out["mtm"] = sp(f"{OCC}*{late_m}", F, lambda u: occ(u) and late(u), lambda u: u.rent or 0)
        out["exp12"] = sp(exp_m, F, exp, lambda u: u.rent or 0)
        nf, nv = sp(f"{OCC}*{live_m}*({G}>={asof})*({G}<={asof}+{NEAR_DAYS})", F,
                    lambda u: occ(u) and not u.month_to_month and u.lease_end is not None and a <= u.lease_end <= near, lambda u: u.rent or 0)
        out["near"] = (f"{out['mtm'][0]}+{nf}", out["mtm"][1] + nv)
        if _has(x, "conc"):
            cm = f"{PAID}*({K}>0)"
            cp = lambda u: paid(u) and (u.concession or 0) > 0  # noqa: E731
            out["conc"] = sp(cm, K, cp, lambda u: u.concession)
            out["burn"] = sp(f'{cm}*(({late_m}+{live_m}*({G}>={asof})*({G}<{_first(asof, 12)}))>0)', K,
                             lambda u: cp(u) and (late(u) or (not u.month_to_month and u.lease_end is not None and a <= u.lease_end < twelve)),
                             lambda u: u.concession)
    elif _has(x, "conc"):
        out["conc"] = sp(f"{PAID}*({K}>0)", K, lambda u: paid(u) and (u.concession or 0) > 0, lambda u: u.concession)
    if _has(x, "bal"):
        owe = sorted((u.balance for u in us if (u.balance or 0) > 0), reverse=True)
        out["owed"] = (f'SUMIF({BL},">0")', sum(owe))
        k = min(TOP_K, len(us))
        arr = "{" + ",".join(str(i) for i in range(1, k + 1)) + "}"
        out["top"] = (f"SUMPRODUCT(LARGE(({BL}>0)*{BL},{arr}))", sum(owe[:k]))
    return out


def analytics_tab(book: Book, pf, ps) -> None:
    props = [x for x in ps if x.rr_tab]
    if not props:
        return
    ws = book.sheet(SHEET, grid=False)
    n = len(ps)
    T = get_column_letter(2 + n)
    how_col = 3 + n
    ws.cell(row=1, column=1, value="Rent roll analytics by property").font = _font(NAVY, True, 14)
    ws.cell(row=2, column=1, value=("Formulas over each property's P# Rent Roll tab. The Portfolio column adds up rents and counts and works its "
                                    "percentages out from those sums. Floorplan and month detail is in each property's own workbook.")).font = _font(GREY, italic=True)
    ws.cell(row=3, column=1, value="A blank cell = that rent roll doesn't show it. A blank Portfolio % = at least one property can't be counted, so the total would mislead.").font = _font(GREY, italic=True)
    _header_row(ws, 5, ["Metric"] + [f"P{x.i + 1}" for x in ps] + ["Portfolio", "How it is computed"], {1, how_col})
    names_row = 6
    ws.cell(row=names_row, column=1, value="Property").font = _font(BLACK, True)
    for x in ps:
        ws.cell(row=names_row, column=2 + x.i, value=x.p.name or "Name not printed").font = _font(BLACK)
    row_of = {k: 7 + i for i, k in enumerate(LABELS)}
    asof_cell = {x.i: f"{x.col}${row_of['asof']}" for x in ps}
    cells = {x.i: _property_cells(x, asof_cell[x.i]) for x in ps}
    for k, label in LABELS.items():
        r = row_of[k]
        ws.cell(row=r, column=1, value=label).font = _font(BLACK, k in RATIOS)
        fmt = FMT.get(k, MONEY)
        if k in HOW:
            ws.cell(row=r, column=how_col, value=HOW[k]).font = _font(GREY, italic=True)
        if k == "asof":
            for x in ps:
                rr = x.p.report.rent_roll
                book.value(ws, r, 2 + x.i, rr.as_of if rr and rr.as_of else None, "yyyy-mm-dd")
            continue
        if k in RATIOS:
            num, den, minus = RATIOS[k]
            for x in ps:
                c = cells[x.i]
                if c.get(num) is None or c.get(den) is None:
                    continue
                nv, dv = c[num][1], c[den][1]
                v = (nv / dv - (1 if minus else 0)) if dv else ""
                book.formula(ws, r, 2 + x.i, f'IFERROR({x.col}{row_of[num]}/{x.col}{row_of[den]}{"-1" if minus else ""},"")', v, fmt)
            # Portfolio %: only when every property with a rent roll shows both parts
            if all(cells[x.i].get(num) is not None and cells[x.i].get(den) is not None for x in props):
                nv = sum(cells[x.i][num][1] for x in props)
                dv = sum(cells[x.i][den][1] for x in props)
                v = (nv / dv - (1 if minus else 0)) if dv else ""
                book.formula(ws, r, 2 + n, f'IFERROR({T}{row_of[num]}/{T}{row_of[den]}{"-1" if minus else ""},"")', v, fmt, bold=True)
            else:
                missing = [f"P{x.i + 1}" for x in props if cells[x.i].get(num) is None or cells[x.i].get(den) is None]
                ws.cell(row=r, column=how_col, value=f"Portfolio blank: {', '.join(missing)} can't be counted").font = _font(GREY, italic=True)
            continue
        have = [x for x in ps if cells[x.i].get(k) is not None]
        for x in have:
            f, v = cells[x.i][k]
            book.formula(ws, r, 2 + x.i, f, round(v, 10) if isinstance(v, float) else v, fmt)
        if have:
            first, last = ps[0].col, ps[-1].col
            book.formula(ws, r, 2 + n, f"SUM({first}{r}:{last}{r})", sum(cells[x.i][k][1] for x in have), fmt, bold=True)
    for c in range(1, how_col + 1):
        ws.cell(row=row_of["units"], column=c).border = TOTAL_BORDER
    _widths(ws, [58] + [16] * n + [16, 70])
    ws.freeze_panes = "B7"
