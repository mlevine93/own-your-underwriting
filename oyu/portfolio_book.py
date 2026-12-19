"""The portfolio workbook: a live Excel model for several properties bought together.

Tabs
- "Summary" and "Deal Summary": the portfolio's headline numbers, with the same row labels as a one-property
  workbook, so the IC memo, the deck and saved deals (oyu/report.py, oyu/deals.py) read them unchanged.
- "Portfolio": one column per property and a Portfolio column: units, occupancy, rents, income, expenses, NOI,
  then the price and the loan split across the properties (by NOI or by units, or the price you type per property).
- "Pro Forma": the properties' NOI year by year, added up, with one loan on the whole portfolio, a sale at the end
  of the hold, and IRR. Each property's value at the exit cap is shown too.
- "P1 Rent Roll", "P1 T-12", ...: what was read from each property's files, one row per unit or line item, each
  with its source cell. These are the only typed-in numbers; everything else is a formula back to them.
- "Flags" (every property's flags plus the portfolio checks) and "Sources" (files, how each was split, fingerprints).

Each property's full one-property workbook (unit mix, operating statement, reconciliation, quick underwrite...) is
written next to this one by the CLI and the web app; this workbook is the roll-up.

Like oyu/workbook.py, every formula is written with the value Python worked out, so previews that don't recalculate
still show numbers; tests/test_portfolio.py recalculates in LibreOffice and checks they match.
"""

from __future__ import annotations

from datetime import date
from typing import Any

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import __version__
from .coa import CATEGORIES, CATEGORY_NAMES
from .portfolio import Portfolio, Property
from .workbook import (
    BLACK, BLUE, GREEN, GREY, INPUT_FILL, MONEY, NAVY, NOI_BORDER, PCT, SECTION_FILL, SEV_FILL, STATUS_WORD, Book, _font,
    _header_row, _print_setup, _widths, q,
)

PORT = "Portfolio"
PF = "Pro Forma"
DS = "Deal Summary"
MAX_HOLD = 10
DATA_TOP = 6  # first data row on the per-property tabs (header in row 5)
INCOME_NAMES = [n for k, n, g in CATEGORIES if g == "income"]
EXPENSE_NAMES = [n for k, n, g in CATEGORIES if g == "expense"]

# Rows on the Portfolio tab (fixed, so the Deal Summary, Pro Forma and memo can point at them).
R = {
    "price_in": 6, "loan_in": 7, "basis_in": 8,
    "head": 10, "name": 11, "rr_from": 12, "t12_from": 13, "as_of": 14, "period": 15,
    "units": 16, "occ": 17, "vac": 18, "nonrev": 19, "phys": 20, "avg_mkt": 21, "avg_rent": 22, "mkt": 23, "rent": 24, "ltl": 25,
    "inc": 26, "exp": 27, "noi": 28, "noi_unit": 29, "ratio": 30, "share": 31,
    "alloc_head": 33, "weight": 34, "price_own": 35, "price_left": 36, "price": 37, "ppu": 38, "cap": 39,
    "loan_own": 40, "loan_left": 41, "loan": 42, "ltv": 43, "dy": 44, "chk_price": 45, "chk_loan": 46, "flags": 48,
}
# Pro Forma inputs (row, label, format, note)
PF_INPUTS = [
    (6, "Income growth per year", "0.00%", "Blank = flat (no growth)"),
    (7, "Expense growth per year", "0.00%", "Blank = flat (no growth)"),
    (8, "Exit cap rate (on the year after the sale)", "0.00%", "Blank = no sale, so no IRR"),
    (9, "Selling costs (% of sale price)", "0.00%", "Blank = none"),
    (10, "Closing costs at purchase ($)", MONEY, "Blank = none"),
    (11, "Replacement reserves ($ per unit per year)", MONEY, "Blank = none. Below NOI"),
    (12, "Interest rate (annual)", "0.00%", "Needed for levered returns when there's a loan"),
    (13, "Amortization (years)", "0", "Blank or 0 = interest-only"),
    (14, "Interest-only years", "0", "Blank = none"),
    (15, "Hold period (years)", "0", "1 to 10. Blank = 5. C15 shows the hold in use"),
]
PF_HEAD = 17
YEARS = [get_column_letter(3 + i) for i in range(MAX_HOLD + 1)]  # C..M = years 1-11
TEN = YEARS[:MAX_HOLD]
HOLD = "$C$15"


def _annual_label(pf: Portfolio) -> str:
    ts = [p.report.t12 for p in pf.properties if p.report.t12]
    return "T-12" if all(not t.partial for t in ts) else "T-12, short statements annualized"


class _P:
    """One property's place in the workbook and the numbers Python works out for the cached values."""

    def __init__(self, i: int, p: Property):
        self.i, self.p = i, p
        self.col = get_column_letter(2 + i)
        self.rr_tab = f"P{i + 1} Rent Roll" if p.report.rent_roll else None
        self.t_tab = f"P{i + 1} T-12" if p.report.t12 else None
        rr, t = p.report.rent_roll, p.report.t12
        self.units = rr.units if rr else []
        self.n = len(self.units)
        self.rr_end = DATA_TOP + max(self.n, 1) - 1
        self.items = t.items if t else []
        self.t_end = DATA_TOP + max(len(self.items), 1) - 1
        self.factor = (12 / t.n_months) if t else 1.0
        occ = [u for u in self.units if u.status == "occupied"]
        paid = [u for u in occ if u.rent and u.rent > 0]
        both = [u for u in paid if u.market_rent and u.market_rent > 0]
        mk = [u for u in self.units if u.market_rent is not None]
        self.v = {
            "units": self.n if rr else "", "occ": len(occ) if rr else "",
            "vac": sum(u.status == "vacant" for u in self.units) if rr else "",
            "nonrev": sum(u.status == "non_revenue" for u in self.units) if rr else "",
            "mkt": sum(u.market_rent for u in mk) if rr else "", "mkt_n": len(mk),
            "rent": sum(u.rent for u in paid) if rr else "", "rent_n": len(paid),
            "ltl_num": sum(u.market_rent - u.rent for u in both), "ltl_den": sum(u.market_rent for u in both),
        }
        v = self.v
        v["phys"] = v["occ"] / v["units"] if rr and self.n else ""
        v["avg_mkt"] = v["mkt"] / v["mkt_n"] if rr and v["mkt_n"] else ""
        v["avg_rent"] = v["rent"] / v["rent_n"] if rr and v["rent_n"] else ""
        v["ltl"] = v["ltl_num"] / v["ltl_den"] if v["ltl_den"] else ""
        if t:
            group = {CATEGORY_NAMES[k]: g for k, _, g in CATEGORIES}
            tot = lambda g: sum(it.total for it in self.items if it.category and group[CATEGORY_NAMES[it.category]] == g) * self.factor  # noqa: E731
            v["inc"], v["exp"] = tot("income"), tot("expense")
            v["noi"] = v["inc"] - v["exp"]
        else:
            v["inc"] = v["exp"] = v["noi"] = ""
        v["noi_unit"] = v["noi"] / self.n if t and rr and self.n else ""
        v["ratio"] = v["exp"] / v["inc"] if t and v["inc"] else ""

    def rr(self, col: str) -> str:
        return f"{q(self.rr_tab)}!${col}${DATA_TOP}:${col}${self.rr_end}"

    def tt(self, col: str) -> str:
        return f"{q(self.t_tab)}!${col}${DATA_TOP}:${col}${self.t_end}"


def _sumifs(ps: _P, names: list[str]) -> str:
    arr = "{" + ",".join(f'"{n}"' for n in names) + "}"
    return f"SUMPRODUCT(SUMIFS({ps.tt('E')},{ps.tt('C')},{arr}))*{q(ps.t_tab)}!$E$3"


def build_portfolio(pf: Portfolio) -> Book:
    book = Book()
    ps = [_P(i, p) for i, p in enumerate(pf.properties)]
    A = _annual_label(pf)
    summary = book.sheet("Summary", grid=False)
    _portfolio_tab(book, pf, ps, A)
    _pro_forma_tab(book, pf, ps, A)
    _deal_summary_tab(book, pf, ps, A)
    _summary_tab(book, pf, ps, A, summary)
    for x in ps:
        if x.rr_tab:
            _rent_roll_tab(book, x)
        if x.t_tab:
            _t12_tab(book, x)
    from .portfolio_analytics import SHEET as AN_SHEET, analytics_tab

    analytics_tab(book, pf, ps)
    _flags_tab(book, pf)
    _sources_tab(book, pf, ps)
    order = ["Summary", DS, PORT, PF, AN_SHEET] + [t for x in ps for t in (x.rr_tab, x.t_tab) if t] + ["Flags", "Sources"]
    book.wb._sheets.sort(key=lambda ws: order.index(ws.title))
    book.wb.active = 0
    return book


def to_portfolio_workbook(pf: Portfolio, cached_values: bool = True) -> bytes:
    return build_portfolio(pf).save(with_cache=cached_values)


def portfolio_name(pf: Portfolio) -> tuple[str, str]:
    """(name, where it came from): what the user typed, else the property names as the files print them."""
    if pf.name:
        return pf.name, "Typed by you"
    names = [p.name for p in pf.properties if p.name]
    if names:
        return " + ".join(names), "The property names as the files print them. Type your portfolio's name here"
    return "", "No property names printed in the files. Type the portfolio's name here"


def _title(book: Book, ws, pf: Portfolio, title: str, cols: int) -> None:
    book.formula(ws, 1, 1, "'Summary'!$B$5&\"\"", portfolio_name(pf)[0]).font = _font(NAVY, True, 14)
    ws.cell(row=2, column=1, value=title).font = _font(NAVY, True, 12)
    ws.cell(row=3, column=1, value=_dates(pf)).font = _font(GREY, italic=True)
    for col in range(1, cols + 1):
        ws.cell(row=3, column=col).border = Border(bottom=Side(style="medium", color=NAVY))
    n = len(pf.errors)
    if n:
        ws.cell(row=4, column=1, value=(f"{n} error(s): something in these files doesn't tie out (see the Flags tab). "
                                        "Check them before you rely on any number here.")).font = _font("B91C1C", True)


def _dates(pf: Portfolio) -> str:
    as_of = sorted({p.report.rent_roll.as_of.isoformat() for p in pf.properties if p.report.rent_roll and p.report.rent_roll.as_of})
    periods = sorted({_period(p) for p in pf.properties if p.report.t12})
    parts = []
    if as_of:
        parts.append("Rent rolls as of " + ", ".join(as_of))
    if periods:
        parts.append("Statements " + "; ".join(periods))
    return "   |   ".join(parts)


def _period(p: Property) -> str:
    t = p.report.t12
    if not t:
        return ""
    span = f"{t.month_labels[0]} to {t.month_labels[-1]}"
    return f"{t.period} {span}"


def _cell(book: Book, ws, r: int, col: int, f: str | None, cached: Any, fmt: str | None = None, bold: bool = False):
    if f is None:
        return book.value(ws, r, col, cached if cached != "" else None, fmt, BLUE, bold)
    return book.formula(ws, r, col, f, cached, fmt, bold=bold)


# ---------------------------------------------------------------- Portfolio tab


def _portfolio_tab(book: Book, pf: Portfolio, ps: list[_P], A: str) -> None:
    ws = book.sheet(PORT, grid=False)
    n = len(ps)
    T = get_column_letter(2 + n)  # the Portfolio column
    how_col = 3 + n
    first, last = ps[0].col, ps[-1].col
    rng = lambda r: f"${first}${r}:${last}${r}"  # noqa: E731
    _title(book, ws, pf, "Portfolio: each property, the total, and the price and loan split across them", how_col)
    ws.cell(row=5, column=1, value="Inputs (yellow cells; blank until you type)").font = _font(NAVY, True)
    for r, label, fmt, note in ((R["price_in"], "Portfolio purchase price", MONEY, "Your number for all the properties together"),
                                (R["loan_in"], "Portfolio loan amount", MONEY, "One loan on the portfolio (blank = no loan)"),
                                (R["basis_in"], "Split the price and loan by", "General",
                                 "Type Units to split by unit count. Blank = by NOI (each property's share of the portfolio NOI)")):
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=3, value=note).font = _font(GREY, italic=True)
    _header_row(ws, R["head"], ["Metric"] + [f"P{x.i + 1}" for x in ps] + ["Portfolio", "How it is computed"], {1, how_col})
    v = {k: [x.v[k] for x in ps] for k in ps[0].v}
    num = lambda xs: [x for x in xs if isinstance(x, (int, float))]  # noqa: E731
    tot: dict[str, Any] = {k: (sum(num(v[k])) if num(v[k]) else "") for k in ("units", "occ", "vac", "nonrev", "mkt", "rent", "inc", "exp", "noi")}
    tot["phys"] = tot["occ"] / tot["units"] if tot["units"] else ""
    mkt_n, rent_n = sum(v["mkt_n"]), sum(v["rent_n"])
    tot["avg_mkt"] = tot["mkt"] / mkt_n if mkt_n else ""
    tot["avg_rent"] = tot["rent"] / rent_n if rent_n else ""
    tot["ltl"] = sum(v["ltl_num"]) / sum(v["ltl_den"]) if sum(v["ltl_den"]) else ""
    both = [(x.v["noi"], x.n) for x in ps if x.rr_tab and x.t_tab]
    tot["noi_unit"] = sum(a for a, _ in both) / sum(b for _, b in both) if both and sum(b for _, b in both) else ""
    tot["ratio"] = tot["exp"] / tot["inc"] if tot["inc"] else ""

    def line(key: str, label: str, fmt: str, per, total_f: str | None, total_v: Any, how: str, bold: bool = False) -> None:
        r = R[key]
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        for x in ps:
            f, cv = per(x)
            _cell(book, ws, r, 2 + x.i, f, cv, fmt, bold)
        if total_f is not None:
            book.formula(ws, r, 2 + n, total_f, total_v, fmt, bold=True)
        ws.cell(row=r, column=how_col, value=how).font = _font(GREY, italic=True)

    texts = [("name", "Property", lambda x: x.p.name or "Not printed in the files"),
             ("rr_from", "Rent roll read from", lambda x: x.p.rr_from or "No rent roll"),
             ("t12_from", "Operating statement read from", lambda x: x.p.t12_from or "No T-12"),
             ("as_of", "Rent roll as of", lambda x: x.p.report.rent_roll.as_of if x.p.report.rent_roll and x.p.report.rent_roll.as_of else None),
             ("period", "Operating statement", lambda x: _period(x.p) or None)]
    for key, label, val in texts:
        ws.cell(row=R[key], column=1, value=label).font = _font(bold=key == "name")
        for x in ps:
            c = book.value(ws, R[key], 2 + x.i, val(x), color=BLUE, bold=key == "name")
            c.alignment = Alignment(wrap_text=key in ("rr_from", "t12_from"), vertical="top")
    ws.cell(row=R["name"], column=how_col, value="As printed: a 'Property:' heading, a Property column, a sheet, or the title rows").font = _font(GREY, italic=True)
    ws.cell(row=R["name"], column=2 + n, value="All properties").font = _font(bold=True)

    def rrf(key, f):  # noqa: E306
        return lambda x: (f(x), x.v[key]) if x.rr_tab else (None, "")

    def tf(key, f):
        return lambda x: (f(x), x.v[key]) if x.t_tab else (None, "")

    c = lambda key: f"{T}{R[key]}"  # noqa: E731  Portfolio column cell
    line("units", "Units", "#,##0", rrf("units", lambda x: f"COUNTA({x.rr('A')})"), f"SUM({rng(R['units'])})", tot["units"], "Unit rows on each P# Rent Roll tab", True)
    line("occ", "Occupied units", "#,##0", rrf("occ", lambda x: f'COUNTIF({x.rr("B")},"Occupied")'), f"SUM({rng(R['occ'])})", tot["occ"], "Status Occupied (current, notice and similar)")
    line("vac", "Vacant units", "#,##0", rrf("vac", lambda x: f'COUNTIF({x.rr("B")},"Vacant")'), f"SUM({rng(R['vac'])})", tot["vac"], "Status Vacant")
    line("nonrev", "Non-revenue units (model/down)", "#,##0", rrf("nonrev", lambda x: f'COUNTIF({x.rr("B")},"Non-revenue")'), f"SUM({rng(R['nonrev'])})", tot["nonrev"], "Model, down, admin or employee units")
    line("phys", "Physical occupancy", PCT, rrf("phys", lambda x: f'IF(N({x.col}{R["units"]})=0,"",{x.col}{R["occ"]}/{x.col}{R["units"]})'),
         f'IF(N({c("units")})=0,"",{c("occ")}/{c("units")})', tot["phys"], "Occupied units / units", True)
    cnt_mkt = "+".join(f"COUNT({x.rr('E')})" for x in ps if x.rr_tab) or "0"
    cnt_rent = "+".join(f'COUNTIFS({x.rr("B")},"Occupied",{x.rr("F")},">0")' for x in ps if x.rr_tab) or "0"
    line("avg_mkt", "Average market rent", MONEY, rrf("avg_mkt", lambda x: f'IF(COUNT({x.rr("E")})=0,"",AVERAGE({x.rr("E")}))'),
         f'IF(({cnt_mkt})=0,"",{c("mkt")}/({cnt_mkt}))', tot["avg_mkt"], "Market rent / units with a market rent")
    line("avg_rent", "Average in-place rent (occupied)", MONEY,
         rrf("avg_rent", lambda x: f'IF(COUNTIFS({x.rr("B")},"Occupied",{x.rr("F")},">0")=0,"",{x.col}{R["rent"]}/COUNTIFS({x.rr("B")},"Occupied",{x.rr("F")},">0"))'),
         f'IF(({cnt_rent})=0,"",{c("rent")}/({cnt_rent}))', tot["avg_rent"], "In-place rent / occupied units with rent")
    line("mkt", "Market rent, all units (monthly)", MONEY, rrf("mkt", lambda x: f"SUM({x.rr('E')})"), f"SUM({rng(R['mkt'])})", tot["mkt"], "Sum of market rent")
    line("rent", "In-place rent, occupied units (monthly)", MONEY, rrf("rent", lambda x: f'SUMIFS({x.rr("F")},{x.rr("B")},"Occupied",{x.rr("F")},">0")'),
         f"SUM({rng(R['rent'])})", tot["rent"], "Sum of in-place rent, occupied units")
    ltl_num = lambda x: f'SUMPRODUCT(({x.rr("B")}="Occupied")*({x.rr("F")}>0)*({x.rr("E")}>0)*({x.rr("E")}-{x.rr("F")}))'  # noqa: E731
    ltl_den = lambda x: f'SUMPRODUCT(({x.rr("B")}="Occupied")*({x.rr("F")}>0)*({x.rr("E")}>0)*{x.rr("E")})'  # noqa: E731
    have = [x for x in ps if x.rr_tab]
    tot_ltl = (f'IF(({"+".join(ltl_den(x) for x in have)})=0,"",({"+".join(ltl_num(x) for x in have)})/({"+".join(ltl_den(x) for x in have)}))'
               if have else '""')
    line("ltl", "Loss-to-lease %", PCT, rrf("ltl", lambda x: f'IF({ltl_den(x)}=0,"",{ltl_num(x)}/{ltl_den(x)})'), tot_ltl, tot["ltl"],
         "Market minus in-place rent / market rent, occupied units with both")
    line("inc", f"Total income ({A})", MONEY, tf("inc", lambda x: _sumifs(x, INCOME_NAMES)), f"SUM({rng(R['inc'])})", tot["inc"],
         "Income-category lines on each P# T-12 tab (x 12/months on a short statement)", True)
    line("exp", f"Total operating expenses ({A})", MONEY, tf("exp", lambda x: _sumifs(x, EXPENSE_NAMES)), f"SUM({rng(R['exp'])})", tot["exp"],
         "Expense-category lines; one-time and below-NOI lines are left out")
    line("noi", f"NOI ({A})", MONEY, tf("noi", lambda x: f"{x.col}{R['inc']}-{x.col}{R['exp']}"), f"SUM({rng(R['noi'])})", tot["noi"],
         "Total income - total operating expenses", True)
    for cc in range(1, how_col):
        ws.cell(row=R["noi"], column=cc).border = NOI_BORDER
    line("noi_unit", f"NOI per unit ({A})", MONEY,
         lambda x: (f'IF(OR({x.col}{R["noi"]}="",N({x.col}{R["units"]})=0),"",{x.col}{R["noi"]}/{x.col}{R["units"]})', x.v["noi_unit"]) if x.rr_tab and x.t_tab else (None, ""),
         f'IF(SUMIFS({rng(R["units"])},{rng(R["noi"])},"<>")=0,"",SUMIFS({rng(R["noi"])},{rng(R["units"])},">0")/SUMIFS({rng(R["units"])},{rng(R["noi"])},"<>"))',
         tot["noi_unit"], "NOI / units; the Portfolio column counts only properties with both a rent roll and a T-12")
    line("ratio", "Expense ratio", PCT, tf("ratio", lambda x: f'IF(N({x.col}{R["inc"]})=0,"",{x.col}{R["exp"]}/{x.col}{R["inc"]})'),
         f'IF(N({c("inc")})=0,"",{c("exp")}/{c("inc")})', tot["ratio"], "Operating expenses / total income")
    share_v = [(x.v["noi"] / tot["noi"] if x.t_tab and tot["noi"] else "") for x in ps]
    line("share", "Share of portfolio NOI", PCT,
         lambda x: (f'IF(OR({x.col}{R["noi"]}="",N({c("noi")})=0),"",{x.col}{R["noi"]}/{c("noi")})', share_v[x.i]) if x.t_tab else (None, ""),
         f'IF(N({c("noi")})=0,"",SUM({rng(R["share"])}))', 1.0 if tot["noi"] else "", "Property NOI / portfolio NOI")

    # ---- price and loan allocation
    _header_row(ws, R["alloc_head"], ["Price and loan, split across the properties"] + [""] * n + ["Portfolio", "How it is computed"], {1, how_col})
    units_basis = f'UPPER(TRIM($B${R["basis_in"]}))="UNITS"'
    weight_v = [max(0.0, x.v["noi"]) if isinstance(x.v["noi"], (int, float)) else 0.0 for x in ps]
    line("weight", "Split weight (NOI, or units if B8 says Units)", "#,##0",
         lambda x: (f'IF({units_basis},N({x.col}{R["units"]}),MAX(0,N({x.col}{R["noi"]})))', weight_v[x.i]),
         f"SUM({rng(R['weight'])})", sum(weight_v), "A property with negative NOI gets no share by NOI: type its price instead")
    for key, label, note in (("price_own", "Your price for this property", "Optional: type it and the rest of the portfolio price is split over the others"),
                             ("loan_own", "Your loan for this property", "Optional: type it and the rest of the portfolio loan is split over the others")):
        ws.cell(row=R[key], column=1, value=label)
        for x in ps:
            cell = ws.cell(row=R[key], column=2 + x.i)
            cell.fill, cell.number_format, cell.font = INPUT_FILL, MONEY, _font(BLUE)
        book.formula(ws, R[key], 2 + n, f'IF(COUNT({rng(R[key])})=0,"",SUM({rng(R[key])}))', "", MONEY)
        ws.cell(row=R[key], column=how_col, value=note).font = _font(GREY, italic=True)
    line("price_left", "Weight still to split the price by", "#,##0",
         lambda x: (f'IF({x.col}{R["price_own"]}="",{x.col}{R["weight"]},0)', weight_v[x.i]),
         f"SUM({rng(R['price_left'])})", sum(weight_v), "The weight of properties with no price typed")
    p_in, l_in = f"$B${R['price_in']}", f"$B${R['loan_in']}"
    line("price", "Allocated price", MONEY,
         lambda x: (f'IF({x.col}{R["price_own"]}<>"",{x.col}{R["price_own"]},IF(OR(N({p_in})=0,N({c("price_left")})=0),"",'
                    f'({p_in}-N({c("price_own")}))*{x.col}{R["price_left"]}/{c("price_left")}))', ""),
         f'IF(COUNT({rng(R["price"])})=0,"",SUM({rng(R["price"])}))', "", "Your price for it, else (portfolio price - prices you typed) x its share of the weight left", True)
    line("ppu", "Price per unit", MONEY, lambda x: (f'IF(OR({x.col}{R["price"]}="",N({x.col}{R["units"]})=0),"",{x.col}{R["price"]}/{x.col}{R["units"]})', ""),
         f'IF(OR({c("price")}="",N({c("units")})=0),"",{c("price")}/{c("units")})', "", "Allocated price / units")
    line("cap", f"Going-in cap rate ({A})", "0.00%", lambda x: (f'IF(OR(N({x.col}{R["price"]})=0,{x.col}{R["noi"]}=""),"",{x.col}{R["noi"]}/{x.col}{R["price"]})', ""),
         f'IF(N({c("price")})=0,"",{c("noi")}/{c("price")})', "", "NOI / allocated price")
    line("loan_left", "Price still to split the loan by", MONEY,
         lambda x: (f'IF({x.col}{R["loan_own"]}="",N({x.col}{R["price"]}),0)', 0.0),
         f"SUM({rng(R['loan_left'])})", 0.0, "The allocated price of properties with no loan typed")
    line("loan", "Allocated loan", MONEY,
         lambda x: (f'IF({x.col}{R["loan_own"]}<>"",{x.col}{R["loan_own"]},IF(OR(N({l_in})=0,N({c("loan_left")})=0),"",'
                    f'({l_in}-N({c("loan_own")}))*{x.col}{R["loan_left"]}/{c("loan_left")}))', ""),
         f'IF(COUNT({rng(R["loan"])})=0,"",SUM({rng(R["loan"])}))', "", "Your loan for it, else (portfolio loan - loans you typed) x its share of the price", True)
    line("ltv", "Loan-to-value", PCT, lambda x: (f'IF(OR({x.col}{R["loan"]}="",N({x.col}{R["price"]})=0),"",{x.col}{R["loan"]}/{x.col}{R["price"]})', ""),
         f'IF(OR({c("loan")}="",N({c("price")})=0),"",{c("loan")}/{c("price")})', "", "Allocated loan / allocated price")
    line("dy", "Debt yield", "0.00%", lambda x: (f'IF(OR(N({x.col}{R["loan"]})=0,{x.col}{R["noi"]}=""),"",{x.col}{R["noi"]}/{x.col}{R["loan"]})', ""),
         f'IF(N({c("loan")})=0,"",{c("noi")}/{c("loan")})', "", "NOI / allocated loan")
    for key, label, src, inp in (("chk_price", "Check: allocated prices less the portfolio price", "price", p_in),
                                 ("chk_loan", "Check: allocated loans less the portfolio loan", "loan", l_in)):
        ws.cell(row=R[key], column=1, value=label).font = _font(GREY, italic=True)
        book.formula(ws, R[key], 2 + n, f'IF(OR(N({inp})=0,{c(src)}=""),"",{c(src)}-{inp})', "", MONEY)
        ws.cell(row=R[key], column=how_col, value="Should be 0. Not 0 means the prices or loans you typed per property add up to more than the total").font = _font(GREY, italic=True)
        ws.conditional_formatting.add(f"{T}{R[key]}", FormulaRule(formula=[f'AND({T}{R[key]}<>"",ABS({T}{R[key]})>0.5)'],
                                                                     fill=PatternFill("solid", fgColor="FEE2E2"), font=_font("B91C1C", True)))
    ws.cell(row=R["flags"], column=1, value="Flags").font = _font(bold=True)
    for x in ps:
        errs = sum(f.severity == "error" for f in x.p.report.flags)
        warns = sum(f.severity == "warning" for f in x.p.report.flags)
        cell = book.value(ws, R["flags"], 2 + x.i, f"{errs} error(s), {warns} warning(s)", color=BLACK)
        if errs:
            cell.font = _font("B91C1C", True)
    pe, pw = sum(f.severity == "error" for f in pf.flags), sum(f.severity == "warning" for f in pf.flags)
    book.value(ws, R["flags"], 2 + n, f"{pe} error(s), {pw} warning(s) across files", color=BLACK)
    ws.cell(row=R["flags"], column=how_col, value="Per property (its files), and for the portfolio (splitting, pairing, the seller's own roll-ups). See the Flags tab").font = _font(GREY, italic=True)
    ws.freeze_panes = f"B{R['head'] + 1}"
    _widths(ws, [44] + [20] * n + [20, 70])
    _print_setup(ws)


# ---------------------------------------------------------------- Pro Forma


def _pro_forma_tab(book: Book, pf: Portfolio, ps: list[_P], A: str) -> None:
    ws = book.sheet(PF, grid=False)
    n = len(ps)
    T = get_column_letter(2 + n)
    P = f"{q(PORT)}!"
    _title(book, ws, pf, "Pro forma: the properties' NOI added up, one loan, a sale at the end of the hold", 13)
    ws.cell(row=5, column=1, value="Inputs (yellow cells; blank until you type). Price and loan are on the Portfolio tab.").font = _font(NAVY, True)
    for r, label, fmt, note in PF_INPUTS:
        ws.cell(row=r, column=1, value=label)
        cell = ws.cell(row=r, column=2)
        cell.fill, cell.number_format, cell.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    book.formula(ws, 15, 3, f"IF(N($B$15)<1,5,MIN({MAX_HOLD},INT($B$15)))", 5, "0", bold=True)
    price, loan = f"{P}${T}${R['price']}", f"{P}${T}${R['loan']}"
    rate, amort, io = "$B$12", "$B$13", "$B$14"
    _header_row(ws, PF_HEAD, ["", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)] + [f"Year {MAX_HOLD + 1} (exit NOI)"], {1})
    tot_inc = sum(x.v["inc"] for x in ps if x.t_tab)
    tot_exp = sum(x.v["exp"] for x in ps if x.t_tab)
    tot_noi = tot_inc - tot_exp
    units_tot = f"N({P}${T}${R['units']})"

    def row(r: int, label: str, cells: dict[str, tuple[str, Any]], fmt: str = MONEY, bold: bool = False, border=None) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        for col, (f, v) in cells.items():
            book.formula(ws, r, ord(col) - 64, f, v, fmt, bold=bold)
            if border is not None:
                ws.cell(row=r, column=ord(col) - 64).border = border
        if border is not None:
            ws.cell(row=r, column=1).border = border

    g = lambda c, i: f"(1+N($B${6 if i else 7}))^({YEARS.index(c)})"  # noqa: E731  growth to year c (year 1 = the T-12)
    r = PF_HEAD + 1
    first_prop = r
    for x in ps:
        noi = x.v["noi"] if x.t_tab else 0.0
        row(r, f"NOI: {x.p.name or f'P{x.i + 1}'}", {c: (f"N({P}${x.col}${R['inc']})*{g(c, 1)}-N({P}${x.col}${R['exp']})*{g(c, 0)}", noi) for c in YEARS})
        r += 1
    last_prop = r - 1
    INC, EXP, NOI, RES, CFB, DS, CFA, BAL = (r + k for k in range(8))
    row(INC, "Total income", {c: (f"N({P}${T}${R['inc']})*{g(c, 1)}", tot_inc) for c in YEARS})
    row(EXP, "Operating expenses", {c: (f"N({P}${T}${R['exp']})*{g(c, 0)}", tot_exp) for c in YEARS})
    row(NOI, "Net operating income", {c: (f"{c}{INC}-{c}{EXP}", tot_noi) for c in YEARS}, bold=True, border=NOI_BORDER)
    row(RES, "Replacement reserves", {c: (f"N($B$11)*{units_tot}", 0.0) for c in TEN})
    row(CFB, "Cash flow before debt service", {c: (f"{c}{NOI}-{c}{RES}", tot_noi) for c in TEN}, bold=True)
    pmt = f"PMT(N({rate})/12,N({amort})*12,-N({loan}))"
    ds = {}
    bal = {}
    for i, c in enumerate(TEN):
        y = i + 1
        io_now = f"OR(N({amort})=0,{y}<=N({io}))"
        ds[c] = (f"IF(N({loan})=0,0,IF({io_now},N({loan})*N({rate}),{pmt}*12))", 0.0)
        bal[c] = (f"IF(N({loan})=0,0,IF({io_now},N({loan}),FV(N({rate})/12,({y}-N({io}))*12,{pmt},-N({loan}))))", 0.0)
    row(DS, "Debt service", ds)
    row(CFA, "Cash flow after debt service", {c: (f"{c}{CFB}-{c}{DS}", tot_noi) for c in TEN}, bold=True)
    row(BAL, "Loan balance, end of year", bal)
    ws.cell(row=BAL + 1, column=1, value=(f"Check: property NOI rows {first_prop}-{last_prop} add up to row {NOI} in every year.")).font = _font(GREY, italic=True)
    chk = {c: (f"SUM({c}{first_prop}:{c}{last_prop})-{c}{NOI}", 0.0) for c in YEARS}
    for col, (f, v) in chk.items():
        book.formula(ws, BAL + 1, ord(col) - 64, f'ROUND({f},2)', 0.0, MONEY).font = _font(GREY, italic=True)

    S = BAL + 3
    ws.cell(row=S, column=1, value="Sale at the end of the hold (C15)").font = _font(NAVY, True)
    exit_noi = f"INDEX($D${NOI}:${YEARS[-1]}${NOI},{HOLD})"
    row(S + 1, "Sale price (next year's NOI / exit cap)", {"B": (f'IF(N($B$8)=0,"",{exit_noi}/$B$8)', "")})
    row(S + 2, "Selling costs", {"B": (f'IF(B{S + 1}="","",-B{S + 1}*N($B$9))', "")})
    row(S + 3, "Loan payoff", {"B": (f'IF(B{S + 1}="","",-INDEX($C${BAL}:${TEN[-1]}${BAL},{HOLD}))', "")})
    row(S + 4, "Net sale proceeds", {"B": (f'IF(B{S + 1}="","",B{S + 1}+B{S + 2}+B{S + 3})', "")}, bold=True)
    ws.cell(row=S + 5, column=1, value="Sale price by property (its NOI the year after the sale / exit cap)").font = _font(GREY, italic=True)
    for k, x in enumerate(ps):
        rr_ = S + 6 + k
        row(rr_, f"  {x.p.name or f'P{x.i + 1}'}", {"B": (f'IF(N($B$8)=0,"",INDEX($D${first_prop + k}:${YEARS[-1]}${first_prop + k},{HOLD})/$B$8)', "")})
    RT = S + 7 + n
    ws.cell(row=RT, column=1, value="Returns").font = _font(NAVY, True)
    no_lev = f"OR(N({price})=0,AND(N({loan})>0,N({rate})<=0),N({price})+N($B$10)-N({loan})<=0)"
    unlev = {"B": (f'IF(N({price})=0,"",-(N({price})+N($B$10)))', "")}
    lev = {"B": (f'IF({no_lev},"",-(N({price})+N($B$10)-N({loan})))', "")}
    for i, c in enumerate(TEN):
        y = i + 1
        unlev[c] = (f'IF({y}>{HOLD},0,{c}{CFB}+IF({y}={HOLD},IF($B${S + 1}="",0,$B${S + 1}+$B${S + 2}),0))', tot_noi if y <= 5 else 0.0)
        lev[c] = (f"IF({y}>{HOLD},0,{c}{CFA}+IF({y}={HOLD},N($B${S + 4}),0))", tot_noi if y <= 5 else 0.0)
    row(RT + 1, "Unlevered cash flows", unlev)
    row(RT + 2, "Levered cash flows", lev)
    L = TEN[-1]
    outs = [
        (RT + 3, "Unlevered IRR", f'IF(OR(B{RT + 1}="",B{S + 1}=""),"",IRR(B{RT + 1}:{L}{RT + 1}))', PCT, "Price + closing costs in; cash flow before debt service and the sale, net of selling costs, out"),
        (RT + 4, "Levered IRR", f'IF(OR(B{RT + 2}="",B{S + 1}=""),"",IRR(B{RT + 2}:{L}{RT + 2}))', PCT, "Equity in; cash flow after debt service and net sale proceeds out"),
        (RT + 5, "Equity multiple", f'IF(OR(B{RT + 2}="",B{S + 1}="",N(B{RT + 2})>=0),"",SUM(C{RT + 2}:{L}{RT + 2})/-B{RT + 2})', '0.00"x"', "Everything back / equity in"),
        (RT + 6, "Cash-on-cash, year 1", f'IF(OR(B{RT + 2}="",N(B{RT + 2})>=0),"",C{CFA}/-B{RT + 2})', PCT, "Year-1 cash flow after debt service / equity"),
        (RT + 7, "DSCR, year 1", f'IF(N(C{DS})=0,"",C{CFB}/C{DS})', '0.00"x"', "Year-1 cash flow before debt service / debt service"),
        (RT + 8, "Equity required", f'IF(N({price})=0,"",N({price})+N($B$10)-N({loan}))', MONEY, "Price + closing costs - loan"),
        (RT + 9, "Total uses", f'IF(N({price})=0,"",N({price})+N($B$10))', MONEY, "Price + closing costs"),
    ]
    for rr_, label, f, fmt, how in outs:
        ws.cell(row=rr_, column=1, value=label).font = _font(bold=True)
        book.formula(ws, rr_, 2, f, "", fmt, bold=True)
        ws.cell(row=rr_, column=3, value=how).font = _font(GREY, italic=True)
    why = (f'IF(AND(N({loan})>0,N({rate})<=0),"Levered returns are blank: type the interest rate in B12.",'
           f'IF(AND(N({price})>0,N({price})+N($B$10)-N({loan})<=0),"Levered returns are blank: the loan covers the whole cost, so there is no equity.",""))')
    book.formula(ws, RT, 2, why, "", "General").font = _font("B91C1C", True)
    ws.cell(row=RT + 11, column=1, value=(
        f"Year 1 is each property's {A} income and expenses; each later year grows by B6 / B7. One loan covers the portfolio "
        "(interest-only for B14 years, then amortizing over B13). The sale is at the end of the hold in C15, at the next year's NOI. "
        "Each property's full one-property model (with its own Quick Underwrite and Pro Forma) is in its own workbook. "
        "Nothing is assumed: blank growth means flat, and returns stay blank until there's a price and an exit cap.")).font = _font(GREY, italic=True)
    book.pf_rows = {"noi": NOI, "ds": DS, "cfb": CFB, "sale": S + 1, "rt": RT}  # type: ignore[attr-defined]
    ws.freeze_panes = f"B{PF_HEAD + 1}"
    _widths(ws, [44] + [15] * 11 + [17])
    _print_setup(ws)


# ---------------------------------------------------------------- Deal Summary and Summary


def _deal_summary_tab(book: Book, pf: Portfolio, ps: list[_P], A: str) -> None:
    ws = book.sheet(DS, grid=False)
    n = len(ps)
    T = get_column_letter(2 + n)
    P, F = f"{q(PORT)}!", f"{q(PF)}!"
    rows_pf = book.pf_rows  # type: ignore[attr-defined]
    _title(book, ws, pf, "Deal summary: the portfolio on one page (links to the other tabs)", 3)
    ws.cell(row=5, column=1, value="Input (yellow cell; blank until you type)").font = _font(NAVY, True)
    ws.cell(row=6, column=1, value="Your target cap rate")
    cell = ws.cell(row=6, column=2)
    cell.fill, cell.number_format, cell.font = INPUT_FILL, "0.00%", _font(BLUE)
    ws.cell(row=6, column=3, value="Blank = no value line. Price and loan are typed on the Portfolio tab, returns inputs on Pro Forma").font = _font(GREY, italic=True)
    port = lambda key: f"{P}${T}${R[key]}"  # noqa: E731
    tot_noi = sum(x.v["noi"] for x in ps if x.t_tab)
    units = sum(x.n for x in ps if x.rr_tab)
    occ = sum(x.v["occ"] for x in ps if x.rr_tab)
    rent_n = sum(x.v["rent_n"] for x in ps)
    rent = sum(x.v["rent"] for x in ps if x.rr_tab)
    errs, warns = len(pf.errors), sum(f.severity == "warning" for _, f in pf.all_flags)
    rt = rows_pf["rt"]
    sections = [
        ("From your files", [
            ("Properties", None, "0", "Portfolio tab: one column each", n),
            ("Units", port("units"), "#,##0", "Portfolio tab", units if units else ""),
            ("Physical occupancy", port("phys"), PCT, "Portfolio tab", occ / units if units else ""),
            ("Average in-place rent (occupied)", port("avg_rent"), MONEY, "Portfolio tab", rent / rent_n if rent_n else ""),
            (f"NOI ({A})", port("noi"), MONEY, "Portfolio tab: the properties' NOI added up", tot_noi if any(x.t_tab for x in ps) else ""),
            ("Underwritten NOI", f"{F}$C${rows_pf['noi']}", MONEY, "Pro Forma, year 1", tot_noi),
            ("Flags", "'Summary'!$B$8", "General", "Review the Flags tab before relying on these numbers", f"{errs} error(s), {warns} warning(s)"),
        ]),
        ("Pricing and value", [
            ("Price", f'IF(N({P}$B${R["price_in"]})>0,{P}$B${R["price_in"]},{port("price")})', MONEY, "Portfolio tab: your portfolio price (else the prices you typed per property)", ""),
            ("Price per unit", port("ppu"), MONEY, "Portfolio tab", ""),
            (f"Going-in cap rate ({A})", port("cap"), "0.00%", "Portfolio tab: NOI / price", ""),
            ("Value at your target cap rate", None, MONEY, "NOI / target cap rate", ""),
            ("Value per unit at your target cap", None, MONEY, "Value / units", ""),
            ("Price less value (+ = paying more)", None, MONEY, "Price - value at your target cap", ""),
        ]),
        ("Debt", [
            ("Loan", f'IF(N({P}$B${R["loan_in"]})>0,{P}$B${R["loan_in"]},{port("loan")})', MONEY, "Portfolio tab", ""),
            ("Loan-to-value", port("ltv"), PCT, "Portfolio tab", ""),
            ("Debt yield", port("dy"), "0.00%", "Portfolio tab", ""),
            ("DSCR, year 1", f"{F}$B${rt + 7}", '0.00"x"', "Pro Forma, after reserves", ""),
            ("Interest-only years", f"{F}$B$14", "0", "Pro Forma input", ""),
        ]),
        ("Sources and uses", [
            ("Total uses", f"{F}$B${rt + 9}", MONEY, "Pro Forma: price + closing costs", ""),
            ("Equity required", f"{F}$B${rt + 8}", MONEY, "Pro Forma: total uses less the loan", ""),
            ("Equity % of total uses", None, PCT, "Equity / total uses", ""),
        ]),
        ("Returns, base case", [
            ("Hold period (years)", f"{F}$C$15", "0", "Pro Forma B15 (blank = 5)", 5),
            ("Unlevered IRR", f"{F}$B${rt + 3}", PCT, "Pro Forma", ""),
            ("Levered IRR", f"{F}$B${rt + 4}", PCT, "Pro Forma", ""),
            ("Equity multiple", f"{F}$B${rt + 5}", '0.00"x"', "Pro Forma", ""),
            ("Cash-on-cash, year 1", f"{F}$B${rt + 6}", PCT, "Pro Forma", ""),
            ("Exit cap rate", f"{F}$B$8", "0.00%", "Pro Forma input", ""),
            ("Sale price at exit", f"{F}$B${rows_pf['sale']}", MONEY, "Pro Forma: the year after the sale's NOI / exit cap", ""),
        ]),
    ]
    r = 8
    at: dict[str, int] = {}
    for title, lines in sections:
        _header_row(ws, r, [title, "", "Where it comes from"], {1, 3})
        r += 1
        for label, ref, fmt, how, cached in lines:
            ws.cell(row=r, column=1, value=label)
            at[label] = r
            if ref is not None:
                book.formula(ws, r, 2, f'IF({ref}="","",{ref})', cached, fmt, color=GREEN)
            elif label == "Properties":
                book.formula(ws, r, 2, f'COUNTA({P}$B${R["name"]}:${get_column_letter(1 + n)}${R["name"]})', n, fmt)
            ws.cell(row=r, column=3, value=how).font = _font(GREY, italic=True)
            r += 1
        r += 1
    v, vu, d, pr = at["Value at your target cap rate"], at["Value per unit at your target cap"], at["Price less value (+ = paying more)"], at["Price"]
    book.formula(ws, v, 2, f'IF(OR(N($B$6)<=0,B{at["Underwritten NOI"]}=""),"",B{at["Underwritten NOI"]}/$B$6)', "", MONEY)
    book.formula(ws, vu, 2, f'IF(OR(B{v}="",N(B{at["Units"]})=0),"",B{v}/B{at["Units"]})', "", MONEY)
    book.formula(ws, d, 2, f'IF(OR(B{v}="",N(B{pr})=0),"",B{pr}-B{v})', "", MONEY)
    e, u_ = at["Equity % of total uses"], at["Total uses"]
    book.formula(ws, e, 2, f'IF(OR(N(B{u_})=0,B{at["Equity required"]}=""),"",B{at["Equity required"]}/B{u_})', "", PCT)
    ws.cell(row=r, column=1, value=("Green = link to another tab; black = worked out here. Blank = not typed yet on the Portfolio or Pro Forma tab. "
                                    "Nothing on this page is assumed.")).font = _font(GREY, italic=True)
    ws.freeze_panes = "A4"
    _widths(ws, [40, 22, 70])
    _print_setup(ws, landscape=False)


def _summary_tab(book: Book, pf: Portfolio, ps: list[_P], A: str, ws) -> None:
    name, where = portfolio_name(pf)
    n = len(ps)
    T = get_column_letter(2 + n)
    P = f"{q(PORT)}!"
    book.formula(ws, 1, 1, 'B5&""', name).font = _font(NAVY, True, 16)
    ws.cell(row=2, column=1, value=f"Portfolio underwriting summary: {n} properties").font = _font(NAVY, True, 12)
    ws.cell(row=3, column=1, value=f"Built by Own Your Underwriting v{__version__} on {date.today().isoformat()}. "
            "Every number is a formula back to the per-property data tabs, or traced on the Sources tab.").font = _font(GREY, italic=True)
    for col in range(1, 5):
        ws.cell(row=3, column=col).border = Border(bottom=Side(style="medium", color=NAVY))
    if pf.errors:
        ws.cell(row=4, column=1, value=(f"{len(pf.errors)} error(s): something in these files doesn't tie out (see the Flags tab). "
                                        "Check them before you rely on any number here.")).font = _font("B91C1C", True)

    def info(r: int, label: str, v: Any, note: str, color: str = BLUE) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=True)
        book.value(ws, r, 2, v, None, color)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)

    info(5, "Property", name or None, where)
    ws["B5"].fill = INPUT_FILL
    as_of = sorted({p.report.rent_roll.as_of for p in pf.properties if p.report.rent_roll and p.report.rent_roll.as_of})
    info(6, "Rent roll as of", as_of[0] if len(as_of) == 1 else (", ".join(d.isoformat() for d in as_of) or None),
         "Every property's rent roll" if len(as_of) == 1 else ("The rent rolls have different dates" if as_of else "No rent roll uploaded"))
    periods = sorted({f"{p.report.t12.month_labels[0]} to {p.report.t12.month_labels[-1]}" for p in pf.properties if p.report.t12})
    info(7, "T-12 period", "; ".join(periods) or None, "Every property's statement" if len(periods) == 1 else
         ("The statements cover different months" if periods else "No T-12 uploaded"))
    errs, warns = len(pf.errors), sum(f.severity == "warning" for _, f in pf.all_flags)
    info(8, "Flags", f"{errs} error(s), {warns} warning(s)", "All properties and the portfolio checks. Review the Flags tab", color=BLACK)
    if errs:
        ws["B8"].font = _font("B91C1C", True)
    ws.cell(row=9, column=1, value="Blue = read from your files or typed in.  Black = formula.  Green = link to another tab.  Yellow cell = fill in if blank.").font = _font(GREY, size=9)
    ws.merge_cells("A9:D9")
    _header_row(ws, 11, ["Section", "Metric", "Value", "How it is computed"], {1, 2, 4})
    have_rr, have_t = any(x.rr_tab for x in ps), any(x.t_tab for x in ps)
    dk = book.cache[PORT]
    lines = [("Portfolio", "Properties", f"COUNTA({P}$B${R['name']}:${get_column_letter(1 + n)}${R['name']})", n, "0", "One column each on the Portfolio tab")]
    if have_rr:
        lines += [("Rent roll", lab, f"{P}${T}${R[k]}", dk.get(f"{T}{R[k]}", ""), fmt, how) for lab, k, fmt, how in (
            ("Total units", "units", "#,##0", "The properties' unit rows added up"),
            ("Occupied units", "occ", "#,##0", "Status Occupied"),
            ("Vacant units", "vac", "#,##0", "Status Vacant"),
            ("Non-revenue units (model/down)", "nonrev", "#,##0", "Model, down, admin or employee units"),
            ("Physical occupancy", "phys", PCT, "Occupied units / total units"),
            ("Market rent, all units (monthly)", "mkt", MONEY, "Sum of market rent"),
            ("Average market rent", "avg_mkt", MONEY, "Market rent / units with a market rent"),
            ("In-place rent, occupied units (monthly)", "rent", MONEY, "Sum of in-place rent, occupied units"),
            ("Average in-place rent (occupied)", "avg_rent", MONEY, "In-place rent / occupied units with rent"),
            ("Loss-to-lease %", "ltl", PCT, "Market minus in-place rent / market rent, occupied units with both"))]
    if have_t:
        lines += [("T-12", lab, f"{P}${T}${R[k]}", dk.get(f"{T}{R[k]}", ""), fmt, how) for lab, k, fmt, how in (
            (f"Total income ({A})", "inc", MONEY, "The properties' income added up"),
            (f"Total operating expenses ({A})", "exp", MONEY, "Below-NOI and one-time lines left out"),
            (f"NOI ({A})", "noi", MONEY, "Total income - total operating expenses"),
            ("Expense ratio", "ratio", PCT, "Operating expenses / total income"),
            (f"NOI per unit ({A})", "noi_unit", MONEY, "Properties with both a rent roll and a T-12"))]
    r, last = 12, None
    for sec, lab, f, v, fmt, how in lines:
        if sec != last:
            c = ws.cell(row=r, column=1, value=sec)
            c.font, c.fill = _font(NAVY, True), SECTION_FILL
            for col in range(2, 5):
                ws.cell(row=r, column=col).fill = SECTION_FILL
            r += 1
            last = sec
        bold = lab in ("Total units", "Physical occupancy", f"NOI ({A})", "Properties")
        ws.cell(row=r, column=2, value=lab).font = _font(bold=bold)
        book.formula(ws, r, 3, f'IF({f}="","",{f})' if "COUNTA" not in f else f, v, fmt, color=GREEN if "COUNTA" not in f else None, bold=bold)
        c = ws.cell(row=r, column=4, value=how)
        c.font, c.alignment = _font(GREY), Alignment(indent=1)
        r += 1
    r += 1
    _header_row(ws, r, ["Property", "Units", f"NOI ({A})", "Where its files came from"], {1, 4})
    for x in ps:
        r += 1
        book.formula(ws, r, 1, f'{P}${x.col}${R["name"]}&""', x.p.name or "Not printed in the files")
        book.formula(ws, r, 2, f'IF({P}${x.col}${R["units"]}="","",{P}${x.col}${R["units"]})', x.v["units"], "#,##0", color=GREEN)
        book.formula(ws, r, 3, f'IF({P}${x.col}${R["noi"]}="","",{P}${x.col}${R["noi"]})', x.v["noi"], MONEY, color=GREEN)
        ws.cell(row=r, column=4, value="; ".join(s for s in (x.p.rr_from, x.p.t12_from) if s)).font = _font(GREY)
    ws.freeze_panes = "A12"
    _widths(ws, [24, 46, 18, 90])
    _print_setup(ws)


# ---------------------------------------------------------------- data tabs


def _rent_roll_tab(book: Book, x: _P) -> None:
    ws = book.sheet(x.rr_tab)
    ws.cell(row=1, column=1, value=x.p.name or "Property name not printed").font = _font(NAVY, True, 12)
    ws.cell(row=2, column=1, value=f"Rent roll as read from {x.p.rr_from}. One row per unit; edit a status or rent here and the Portfolio tab follows.").font = _font(GREY, italic=True)
    from .portfolio_analytics import EXTRA, extra_values

    _header_row(ws, 5, ["Unit", "Status", "Floorplan", "Sq ft", "Market rent", "In-place rent", "Lease end", "Source row"]
                + [h for _, h in EXTRA.values()], {1, 2, 3, 8, 10, 11, 12})
    for k, u in enumerate(x.units):
        r = DATA_TOP + k
        book.value(ws, r, 1, u.unit)
        book.value(ws, r, 2, STATUS_WORD.get(u.status, u.status))
        book.value(ws, r, 3, u.floorplan or None)
        book.value(ws, r, 4, u.sqft, "#,##0")
        book.value(ws, r, 5, u.market_rent, "#,##0.00")
        book.value(ws, r, 6, u.rent, "#,##0.00")
        book.value(ws, r, 7, u.lease_end)
        book.value(ws, r, 8, u.row_ref, color=GREY)
        for key, v in extra_values(u).items():  # read for the Rent Roll Analytics tab
            col, _ = EXTRA[key]
            book.value(ws, r, ord(col) - 64, v, "#,##0.00" if key in ("prior", "conc", "bal") else None)
    ws.freeze_panes = f"A{DATA_TOP}"
    ws.auto_filter.ref = f"A5:O{x.rr_end}"
    _widths(ws, [12, 13, 14, 9, 13, 13, 12, 26, 12, 10, 14, 11, 11, 12, 12])


def _t12_tab(book: Book, x: _P) -> None:
    ws = book.sheet(x.t_tab)
    t = x.p.report.t12
    ws.cell(row=1, column=1, value=x.p.name or "Property name not printed").font = _font(NAVY, True, 12)
    ws.cell(row=2, column=1, value=(f"{t.period} statement ({t.month_labels[0]} to {t.month_labels[-1]}) as read from {x.p.t12_from}. "
                                    "One row per line item; change a category here and the Portfolio tab follows.")).font = _font(GREY, italic=True)
    ws.cell(row=3, column=4, value="Annualize (x 12 / months)").font = _font(bold=True)
    book.formula(ws, 3, 5, f"12/{t.n_months}", x.factor, "0.0000")
    _header_row(ws, 5, ["Line item (as in file)", "Account", "Category", "Group", f"{t.period} (sum of months)", "Source row"], {1, 2, 3, 4, 6})
    group = {n: g for _, n, g in CATEGORIES}
    for k, it in enumerate(x.items):
        r = DATA_TOP + k
        cat = CATEGORY_NAMES[it.category] if it.category else "NOT MAPPED"
        book.value(ws, r, 1, it.label)
        book.value(ws, r, 2, it.account or None)
        book.value(ws, r, 3, cat)
        book.value(ws, r, 4, group.get(cat, ""), color=GREY)
        book.value(ws, r, 5, it.total, "#,##0.00")
        book.value(ws, r, 6, it.row_ref, color=GREY)
    ws.freeze_panes = f"A{DATA_TOP}"
    ws.auto_filter.ref = f"A5:F{x.t_end}"
    _widths(ws, [36, 14, 44, 12, 18, 24])


def _flags_tab(book: Book, pf: Portfolio) -> None:
    ws = book.sheet("Flags")
    _header_row(ws, 1, ["Severity", "Property", "File", "What to check", "Cell"])
    rows = pf.all_flags
    for r, (prop, f) in enumerate(rows, start=2):
        src = {"rent_roll": "Rent roll", "t12": "T-12"}.get(f.source, f.source)
        for c, v in enumerate([f.severity, prop, src, f.message, f.ref], start=1):
            cell = book.value(ws, r, c, v, color=BLACK)
            cell.fill = SEV_FILL.get(f.severity, PatternFill())
            cell.alignment = Alignment(wrap_text=c == 4, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{max(len(rows) + 1, 2)}"
    _widths(ws, [10, 20, 10, 100, 24])


def _sources_tab(book: Book, pf: Portfolio, ps: list[_P]) -> None:
    ws = book.sheet("Sources")
    _header_row(ws, 1, ["Property", "File", "Where in the file", "SHA-256 fingerprint", "Size"])
    r = 2
    for x in ps:
        for role, where, digest, size in x.p.report.inputs:
            book.value(ws, r, 1, x.p.name or f"P{x.i + 1}", color=BLACK)
            book.value(ws, r, 2, role, color=BLACK)
            book.value(ws, r, 3, where, color=BLACK)
            book.value(ws, r, 4, digest, color=GREY)
            book.value(ws, r, 5, f"{size:,} bytes", color=GREY)
            r += 1
    r += 1
    ws.cell(row=r, column=1, value="How the portfolio numbers are built").font = _font(NAVY, True)
    notes = [
        "Each property's numbers are formulas over its own P# Rent Roll and P# T-12 tabs, which hold what was read from the files, "
        "each row with its source cell. The Portfolio column adds the properties up.",
        "A file that holds several properties is split by its 'Property:' headings, its Property column, or its sheets (one per property); "
        "each property's rows keep their original cell references. The Flags tab says how each file was split.",
        "Rent rolls and T-12s are paired by the property name the files print. A pair the names can't make is left unpaired and flagged.",
        "The seller's own roll-ups (a Grand Total row, a Consolidated statement) are tie-outs: they must equal the properties added up, "
        "or the Flags tab shows an error.",
        "The price and loan are split by NOI (or units, if you type Units on the Portfolio tab) unless you type a property's own number.",
        "The SHA-256 fingerprint proves which exact file each number came from. The files themselves are not kept.",
    ]
    for k, t in enumerate(notes, start=1):
        ws.cell(row=r + k, column=1, value=t).font = _font(GREY)
    ws.freeze_panes = "A2"
    _widths(ws, [20, 10, 80, 66, 14])
