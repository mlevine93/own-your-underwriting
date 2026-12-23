"""The output workbook: a live Excel model, not pasted values.

Layout
- Data tabs ("Rent Roll (clean)", "T-12 (mapped)") hold what was read from the files, one row per unit or
  line item, header in row 1 so they filter and pivot. These are the only typed-in numbers.
- Every total, subtotal, average, ratio, annualization and tie-out on the other tabs is an Excel formula
  that points back at those two tabs. Change a category on "T-12 (mapped)" or fix a rent on the rent roll
  and the whole workbook moves.
- "Model Link" lists the key outputs in fixed rows (same row on every deal) with workbook names
  (oyu_noi_t12 ...), so an analyst's own model can point at them. See docs/TEMPLATES.md.

Colors follow the usual modeling convention: blue = from the files (or typed in), black = formula,
green = a link to another tab.

Each formula cell is also written with the value Python computed, so phones, previews and email
attachments that don't recalculate still show numbers. tests/test_workbook.py recalculates the file in
LibreOffice and checks every formula lands on the same number.
"""

from __future__ import annotations

import io
import re
import zipfile
from datetime import date, datetime
from typing import TYPE_CHECKING, Any, Callable
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from .header import split_code
from . import __version__
from .coa import CATEGORIES, CATEGORY_NAMES, DEDUCTIONS, OTHER_TYPE_NAMES, other_income_type
from .thresholds import fmt_value

if TYPE_CHECKING:
    from .pipeline import Report

# ---------- look ----------
FONT = "Arial"
NAVY = "1F3864"
BLUE, BLACK, GREEN, GREY = "0000FF", "000000", "008000", "595959"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
SECTION_FILL = PatternFill("solid", fgColor="DCE3EF")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
SEV_FILL = {"error": PatternFill("solid", fgColor="FEE2E2"), "warning": PatternFill("solid", fgColor="FEF3C7"), "info": PatternFill("solid", fgColor="E0F2FE")}
THIN = Side(style="thin", color="7F7F7F")
TOTAL_BORDER = Border(top=THIN)
NOI_BORDER = Border(top=THIN, bottom=Side(style="double", color="000000"))

MONEY = '#,##0_);(#,##0);"-"_)'
MONEY2 = '#,##0.00_);(#,##0.00);"-"_)'
PCT = '0.0%_);(0.0%);"-"_)'
PCT_DIFF = '+0.0%;-0.0%;0.0%'
COUNT = '#,##0_);(#,##0);"-"_)'
DATE = "yyyy-mm-dd"

STATUS_WORD = {"occupied": "Occupied", "vacant": "Vacant", "non_revenue": "Non-revenue", "unknown": "Unknown"}
RR_SHEET, MAP_SHEET, OS_SHEET = "Rent Roll (clean)", "T-12 (mapped)", "Operating Statement"


def q(title: str) -> str:
    """A sheet name as Excel wants it inside a formula."""
    return "'" + title.replace("'", "''") + "'"


def _font(color: str = BLACK, bold: bool = False, size: int = 10, italic: bool = False) -> Font:
    return Font(name=FONT, color=color, bold=bold, size=size, italic=italic)


class Book:
    """openpyxl workbook plus the value behind every formula, so the saved file can carry cached results."""

    def __init__(self) -> None:
        self.wb = Workbook()
        self.cache: dict[str, dict[str, Any]] = {}

    def sheet(self, title: str, grid: bool = True):
        ws = self.wb.active if not self.cache and self.wb.active.title == "Sheet" else self.wb.create_sheet()
        ws.title = title
        ws.sheet_view.showGridLines = grid
        self.cache[title] = {}
        return ws

    def value(self, ws, row: int, col: int, v: Any, fmt: str | None = None, color: str = BLUE, bold: bool = False):
        """A number or text read from the files (or a label). Text from a file is never run as a formula."""
        c = ws.cell(row=row, column=col, value=v)
        if isinstance(v, str) and v.startswith("="):
            c.data_type = "s"  # a label like "=Total" in a file stays text, never an Excel formula
        if isinstance(v, datetime):
            v = v.date()
        c.font = _font(color, bold)
        if fmt:
            c.number_format = fmt
        elif isinstance(v, date):
            c.number_format = DATE
        return c

    def formula(self, ws, row: int, col: int, f: str, cached: Any, fmt: str | None = None, color: str | None = None, bold: bool = False):
        """A live formula. Green when it is only a link to another tab, black when it calculates."""
        if color is None:
            color = GREEN if _LINK.fullmatch(f) else BLACK
        c = ws.cell(row=row, column=col, value="=" + f)
        c.font = _font(color, bold)
        if fmt:
            c.number_format = fmt
        self.cache[ws.title][c.coordinate] = cached
        return c

    def save(self, with_cache: bool = True) -> bytes:
        buf = io.BytesIO()
        self.wb.save(buf)
        if not with_cache:
            return buf.getvalue()
        return _add_cached_values(buf.getvalue(), [self.cache.get(ws.title, {}) for ws in self.wb.worksheets])


_LINK = re.compile(r"'[^']+'!\$?[A-Z]+\$?\d+(&\"\")?")
_FORMULA_CELL = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)><f>(.*?)</f>(?:<v\s*/>|<v>[^<]*</v>)?</c>', re.S)


def _excel_serial(d: date) -> int:
    return (d - date(1899, 12, 30)).days


def _add_cached_values(data: bytes, caches: list[dict[str, Any]]) -> bytes:
    """Write each formula's computed value into the sheet XML (openpyxl writes formulas with no value)."""
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            raw = src.read(item.filename)
            m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
            if m and int(m.group(1)) <= len(caches) and caches[int(m.group(1)) - 1]:
                cache = caches[int(m.group(1)) - 1]

                def fill(mt: re.Match, cache=cache) -> str:
                    ref, attrs, f = mt.group(1), mt.group(2), mt.group(3)
                    attrs = re.sub(r'\s+t="[^"]*"', "", attrs)
                    if ref not in cache:
                        return mt.group(0)
                    v = cache[ref]
                    if isinstance(v, bool):
                        return f'<c r="{ref}"{attrs} t="b"><f>{f}</f><v>{int(v)}</v></c>'
                    if isinstance(v, datetime):
                        v = v.date()
                    if isinstance(v, date):
                        v = _excel_serial(v)
                    if isinstance(v, (int, float)):
                        return f'<c r="{ref}"{attrs}><f>{f}</f><v>{repr(float(v)) if isinstance(v, float) else v}</v></c>'
                    return f'<c r="{ref}"{attrs} t="str"><f>{f}</f><v>{escape("" if v is None else str(v))}</v></c>'

                raw = _FORMULA_CELL.sub(fill, raw.decode("utf-8")).encode("utf-8")
            dst.writestr(item, raw)
    return out.getvalue()


# ---------- shared layout helpers ----------

def _header_row(ws, row: int, values: list[str], text_cols: set[int] | None = None) -> None:
    """Navy header row. Text columns are left-aligned, number columns right-aligned (all left when text_cols is None)."""
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.fill, c.font = HEADER_FILL, _font("FFFFFF", bold=True)
        left = text_cols is None or i in text_cols
        c.alignment = Alignment(vertical="center", horizontal="left" if left else "right", wrap_text=True)
    ws.row_dimensions[row].height = 28


def _widths(ws, widths: list[float]) -> None:
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _print_setup(ws, landscape: bool = True) -> None:
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.oddFooter.left.text = "Own Your Underwriting"
    ws.oddFooter.right.text = "Page &P of &N"


class Ctx:
    """What the formula builders need to know about where things landed."""

    def __init__(self, report: Report):
        self.report = report
        self.summary_cell: dict[str, str] = {}  # metric name -> "'Summary'!$C$12"
        self.summary_local: dict[str, str] = {}  # metric name -> "$C$12" (same-sheet reference)
        self.property_cell = "'Summary'!$B$5"
        self.rr: dict[str, str] = {}  # field -> absolute range on the rent roll tab
        self.os_row: dict[str, int] = {}  # category key or "income"/"expense"/"noi" -> row on the Operating Statement
        self.os_month_cols: list[str] = []
        self.os_t12_col = self.os_t3_col = ""  # os_t12_col = the yearly column (the T-12, or "T-6 annualized" on a short statement)
        self.os_total_col = ""  # sum of the statement's months (same as os_t12_col on a full T-12)
        self.os_vals: dict[str, tuple[float, float]] = {}  # same keys as os_row -> (T-12, T-3 annualized)
        self.recon_diff: list[str | None] = []  # per check, the Reconciliation difference cell
        self.bed_cells: dict[str, tuple[int, dict]] = {}  # bedroom group label -> (row on Unit Mix, its bed_mix row)
        self.ob_expense_row = 0  # total operating expenses row on the Operating Build tab
        self.reno_cell = ""  # Unit Mix cell with the weighted renovation premium proven on the rent roll ("" = none)
        self.mix_total_row = 0  # Unit Mix "Total / average" row (C = occupied units, G = avg in-place rent, occupied)


def _title_block(book: Book, ws, ctx: Ctx, title: str, cols: int) -> None:
    """Rows 1-3: property name (linked to the Summary), tab title, dates."""
    rep = ctx.report
    book.formula(ws, 1, 1, f"{ctx.property_cell}&\"\"", _property(rep)[0] or "").font = _font(NAVY, True, 14)
    c = ws.cell(row=2, column=1, value=title)
    c.font = _font(NAVY, True, 12)
    ws.cell(row=3, column=1, value=_dates_line(rep)).font = _font(GREY, italic=True)
    for col in range(1, cols + 1):
        ws.cell(row=3, column=col).border = Border(bottom=Side(style="medium", color=NAVY))
    _error_banner(ws, rep)


def _error_banner(ws, rep: Report) -> None:
    """Row 4, in red, on every summary-style tab when the run has errors: the workbook still opens (flag, never block),
    but nobody should read a number off it without seeing that something didn't tie."""
    n = len(rep.errors)
    if n:
        ws.cell(row=4, column=1, value=(
            f"{n} error(s): something in these files doesn't tie out (see the Flags tab). Check them before you rely on any number here.")
        ).font = _font("B91C1C", True)


def _property(rep: Report) -> tuple[str | None, str]:
    """(name, where it came from). Rent roll first, then the T-12; None when neither prints one."""
    rr_name = rep.rent_roll.property_name if rep.rent_roll else None
    t_name = rep.t12.property_name if rep.t12 else None
    for got, file in ((rr_name, "rent roll"), (t_name, "T-12")):
        if got:
            shown, code = split_code(got[0])
            where = f"Read from the {file}, cell {got[1]}"
            return shown, where + (f" (printed as '{got[0]}'; the property code '{code}' is left off)" if code else "")
    return None, "Not printed in the files. Type the property name here."


def _period(rep: Report) -> str:
    if not rep.t12:
        return ""
    labels = rep.t12.month_labels
    span = f"{labels[0]} to {labels[-1]}"
    return span if not rep.t12.partial else f"{span} ({len(labels)} months, not a full T-12)"


def _dates_line(rep: Report) -> str:
    parts = []
    if rep.rent_roll and rep.rent_roll.as_of:
        parts.append(f"Rent roll as of {rep.rent_roll.as_of.isoformat()}")
    if rep.t12:
        parts.append(f"{rep.t12.period} {_period(rep)}")
    return "   |   ".join(parts)


# ---------- rent roll ----------

def _rent_roll_tab(book: Book, ctx: Ctx) -> None:
    rr = ctx.report.rent_roll
    ws = book.sheet(RR_SHEET)
    charges = any(u.charges for u in rr.units)
    subsidy = any(u.subsidized for u in rr.units)
    states = any(u.lease_state for u in rr.units) or any(m.name == "Leased %" for _, m in ctx.report.metrics)
    balance = "balance" in rr.columns
    conc = "concession" in rr.columns or any(u.concession for u in rr.units)
    beds = bool(rr.bed_mix)
    trade = any(f in rr.columns for f in ("prior_rent", "move_in", "lease_type"))
    dates = "lease_start" in rr.columns or "lease_end" in rr.columns
    cols = ["Unit", "Floorplan", "Sq ft", "Market rent", "In-place rent", "Loss-to-lease", "Status", "Status in file",
            "Lease start", "Lease end", "Month-to-month", "Source row"]
    cols += ["Notice / pre-lease"] if states else []
    cols += ["Balance owed"] if balance else []
    cols += ["Concession (monthly)", "Effective rent", "Concession cell"] if conc else []
    cols += ["Beds", "Baths", "Beds read from"] if beds else []
    cols += ["Move-in", "New / renewal", "Prior rent", "Trade-out"] if trade else []
    cols += ["Lease date check"] if dates else []
    cols += ["Other charges", "Charge detail (code: amount @ cell)"] if charges else []  # after notice / balance
    cols += ["Subsidy / program (as in file)", "Subsidy cell"] if subsidy else []
    cols += ["Finish (Renovated / Classic)", "Finish read from"]  # always there, so units can be marked by hand
    _header_row(ws, 1, cols)
    letter = {name: get_column_letter(i) for i, name in enumerate(cols, start=1)}
    n = len(rr.units)
    last = n + 1
    for key, name in (("unit", "Unit"), ("floorplan", "Floorplan"), ("sqft", "Sq ft"), ("market", "Market rent"), ("rent", "In-place rent"),
                      ("ltl", "Loss-to-lease"), ("status", "Status"), ("lease_start", "Lease start"), ("lease_end", "Lease end"),
                      ("mtm", "Month-to-month"), ("lease_state", "Notice / pre-lease"), ("balance", "Balance owed"),
                      ("concession", "Concession (monthly)"), ("effective", "Effective rent"), ("other", "Other charges"),
                      ("beds", "Beds"), ("move_in", "Move-in"), ("kind", "New / renewal"), ("prior", "Prior rent"),
                      ("trade", "Trade-out"), ("date_check", "Lease date check"), ("finish", "Finish (Renovated / Classic)")):
        if name in letter:
            ctx.rr[key] = f"{q(RR_SHEET)}!${letter[name]}$2:${letter[name]}${last}"
    if subsidy:
        L = letter["Subsidy / program (as in file)"]
        ctx.rr["subsidy"] = f"{q(RR_SHEET)}!${L}$2:${L}${last}"
    D, E, G = letter["Market rent"], letter["In-place rent"], letter["Status"]
    for r, u in enumerate(rr.units, start=2):
        status = STATUS_WORD.get(u.status, u.status)
        vals = {"Unit": u.unit, "Floorplan": u.floorplan, "Sq ft": u.sqft, "Market rent": u.market_rent, "In-place rent": u.rent,
                "Status": status, "Status in file": u.raw_status, "Lease start": u.lease_start, "Lease end": u.lease_end,
                "Month-to-month": "Yes" if u.month_to_month else None, "Source row": u.row_ref}
        if states:
            vals["Notice / pre-lease"] = u.lease_state or None
        if balance:
            vals["Balance owed"] = u.balance
        if beds:
            vals["Beds"], vals["Baths"], vals["Beds read from"] = u.beds, u.baths, u.beds_ref or None
        if trade:
            vals["Move-in"], vals["New / renewal"], vals["Prior rent"] = u.move_in, u.lease_kind or None, u.prior_rent
        if dates:
            vals["Lease date check"] = u.date_issue or None
        if conc:
            vals["Concession (monthly)"] = u.concession
            vals["Concession cell"] = u.concession_ref or None
        if charges:
            vals["Other charges"] = u.other_charges
            vals["Charge detail (code: amount @ cell)"] = "; ".join(f"{c}: {a:,.2f} @ {ref}" for c, a, ref in u.charges)
        if subsidy:
            vals["Subsidy / program (as in file)"] = u.subsidy or None
            vals["Subsidy cell"] = u.subsidy_ref or None
        vals["Finish (Renovated / Classic)"], vals["Finish read from"] = u.finish or None, u.finish_ref or None
        for name, v in vals.items():
            fmt = MONEY2 if name in ("Market rent", "In-place rent", "Other charges", "Balance owed", "Concession (monthly)", "Prior rent") else DATE if name == "Move-in" else (
                "#,##0" if name == "Sq ft" else ("0.0" if name == "Baths" else ("0" if name == "Beds" else None)))
            color = GREY if name in ("Source row", "Subsidy cell", "Status in file", "Charge detail (code: amount @ cell)", "Concession cell", "Beds read from", "Finish read from") else BLUE
            if name in ("Status", "New / renewal", "Lease date check"):
                color = BLACK  # our reading of the status word / the lease type or move-in date
            book.value(ws, r, cols.index(name) + 1, v, fmt, color)
        ltl = (u.market_rent - u.rent) if u.status == "occupied" and u.rent and u.market_rent else ""
        book.formula(ws, r, cols.index("Loss-to-lease") + 1, f'IF(AND({G}{r}="Occupied",{E}{r}<>0,{D}{r}<>0),{D}{r}-{E}{r},"")', ltl, MONEY2)
        if trade:
            P = letter["Prior rent"]
            t = (u.rent - u.prior_rent) if u.status == "occupied" and u.rent and u.prior_rent else ""
            book.formula(ws, r, cols.index("Trade-out") + 1, f'IF(AND({G}{r}="Occupied",{E}{r}<>0,N({P}{r})>0),{E}{r}-{P}{r},"")', t, MONEY2)
        if conc:
            K = letter["Concession (monthly)"]
            eff = u.effective_rent if u.status == "occupied" and u.rent else ""
            book.formula(ws, r, cols.index("Effective rent") + 1, f'IF(AND({G}{r}="Occupied",{E}{r}<>0),{E}{r}-N({K}{r}),"")', eff, MONEY2)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"
    _widths(ws, [10, 12, 8, 12, 12, 12, 12, 16, 11, 11, 10, 22] + ([16] if states else []) + ([12] if balance else [])
            + ([12, 12, 14] if conc else []) + ([7, 7, 14] if beds else []) + ([11, 12, 12, 11] if trade else []) + ([50] if dates else []) + ([12, 60] if charges else []) + ([30, 16] if subsidy else []) + [16, 16])
    _print_setup(ws)


def _rr_formulas(ctx: Ctx) -> dict[str, str]:
    """Summary metric name -> formula, for the rent roll metrics."""
    r = ctx.rr
    if not r:
        return {}
    S = ctx.summary_local
    U, C, D, E, F, G = r["unit"], r["sqft"], r["market"], r["rent"], r["ltl"], r["status"]
    occ = f'({G}="Occupied")'
    paid = f'{occ}*({E}<>0)'
    out = {
        "Total units": f"COUNTA({U})",
        "Occupied units": f'COUNTIF({G},"Occupied")',
        "Vacant units": f'COUNTIF({G},"Vacant")',
        "Non-revenue units (model/down)": f'COUNTIF({G},"Non-revenue")',
        "Units with unrecognized status": f'COUNTIF({G},"Unknown")',
        "Total rentable sq ft": f"SUM({C})",
        "Market rent, all units (monthly)": f"SUM({D})",
        "In-place rent, occupied units (monthly)": f'SUMIF({G},"Occupied",{E})',
        "Loss-to-lease (monthly)": f"SUM({F})",
    }
    if "Total units" in S and "Occupied units" in S:
        out["Physical occupancy"] = f'IFERROR({S["Occupied units"]}/{S["Total units"]},"")'
    if "Total rentable sq ft" in S:
        out["Average unit size (sq ft)"] = f'IFERROR({S["Total rentable sq ft"]}/COUNTIF({C},">0"),"")'
    if (m := S.get("Market rent, all units (monthly)")):
        out["Market rent, all units (annual GPR)"] = f"{m}*12"
        out["Average market rent"] = f'IFERROR({m}/COUNT({D}),"")'
    if (ip := S.get("In-place rent, occupied units (monthly)")):
        out["Average in-place rent (occupied)"] = f'IFERROR({ip}/SUMPRODUCT({paid}),"")'
        if (m := S.get("Market rent, all units (monthly)")):
            out["Economic occupancy (rent roll)"] = f'IFERROR({ip}/{m},"")'
    if (ltl := S.get("Loss-to-lease (monthly)")):
        out["Loss-to-lease %"] = f'IFERROR({ltl}/SUMPRODUCT({paid}*({D}<>0),{D}),"")'
    out.update(_leasing_formulas(ctx, paid))
    from .rentroll import CONC
    if (K := r.get("concession")):
        out[CONC["count"]] = f"SUMPRODUCT({paid}*({K}>0))"
        out[CONC["total"]] = f"SUMPRODUCT({paid},{K})"
        if (ip := S.get("In-place rent, occupied units (monthly)")) and (c := S.get(CONC["total"])):
            out[CONC["effective"]] = f"{ip}-{c}"
            out[CONC["pct"]] = f'IFERROR({c}/{ip},"")'
        if (eff := S.get(CONC["effective"])):
            out[CONC["avg_effective"]] = f'IFERROR({eff}/SUMPRODUCT({paid}),"")'
    if (DC := r.get("date_check")):
        from .rentroll import DATE_CHECK_METRIC
        out[DATE_CHECK_METRIC] = f"COUNTA({DC})"
    if (Bd := r.get("beds")):
        out["Total bedrooms"] = f"SUM({Bd})"
        if (m := S.get("Market rent, all units (monthly)")):
            out["Average market rent per bedroom"] = f'IFERROR({m}/SUMPRODUCT(({D}<>"")*(({Bd}<1)+({Bd}>=1)*{Bd})),"")'
    if (OC := r.get("other")):
        out[CONC["other"]] = f'SUMIF({G},"Occupied",{OC})'
        if (o := S.get(CONC["other"])):
            out[CONC["other_per_unit"]] = f'IFERROR({o}/COUNTIF({G},"Occupied"),"")'
    if "subsidy" in r:
        sub = r["subsidy"]
        mr_both = f'({sub}="")*{paid}*({D}<>0)'
        out["Subsidized / affordable units"] = f"COUNTA({sub})"
        out["Market rent, subsidized units (monthly)"] = f'SUMPRODUCT(--({sub}<>""),{D})'
        out["In-place rent, subsidized units (monthly)"] = f'SUMPRODUCT(({sub}<>"")*{occ},{E})'
        out["In-place rent, market-rate units (monthly)"] = f'SUMPRODUCT(({sub}="")*{occ},{E})'
        out["Loss-to-lease, market-rate units only (monthly)"] = f"SUMPRODUCT({mr_both}*({D}-{E}))"
        if (x := S.get("Loss-to-lease, market-rate units only (monthly)")):
            out["Loss-to-lease %, market-rate units only"] = f'IFERROR({x}/SUMPRODUCT({mr_both},{D}),"")'
    return out


def _leasing_formulas(ctx: Ctx, paid: str) -> dict[str, str]:
    """Formulas for rentroll._leasing_metrics, same names. Only the ones whose columns are on the rent roll tab."""
    from .rentroll import RECENT, RECENT_DAYS

    r, S, out = ctx.rr, ctx.summary_local, {}
    C, D, E, G = r["sqft"], r["market"], r["rent"], r["status"]
    asof = "$B$6"
    if (LS := r.get("lease_state")):
        out["Units on notice, not re-leased"] = f'COUNTIF({LS},"Notice")'
        out["Units on notice, re-leased"] = f'COUNTIF({LS},"Notice, re-leased")'
        out["Vacant units, pre-leased"] = f'COUNTIF({LS},"Pre-leased")'
        out["Units in eviction"] = f'COUNTIF({LS},"Eviction")'
        if all(k in S for k in ("Total units", "Occupied units", "Vacant units", "Units on notice, not re-leased", "Vacant units, pre-leased")):
            n, p = S["Units on notice, not re-leased"], S["Vacant units, pre-leased"]
            out["Leased %"] = f'IFERROR(({S["Occupied units"]}-{n}+{p})/{S["Total units"]},"")'
            out["Exposure %"] = f'IFERROR(({S["Vacant units"]}-{p}+{n})/{S["Total units"]},"")'
    if (MT := r.get("mtm")) and (LE := r.get("lease_end")):
        out["Month-to-month leases"] = f'COUNTIFS({G},"Occupied",{MT},"Yes")'
        out["Leases past their end date (holdover)"] = f'COUNTIFS({G},"Occupied",{MT},"<>Yes",{LE},"<"&{asof})'
    out["Average market rent per sq ft"] = f'IFERROR(SUMPRODUCT(({C}>0)*({D}<>""),{D})/SUMPRODUCT(({C}>0)*({D}<>""),{C}),"")'
    occ_sf = f'({G}="Occupied")*({C}>0)*({E}<>0)'
    out["Average in-place rent per sq ft (occupied)"] = f'IFERROR(SUMPRODUCT({occ_sf},{E})/SUMPRODUCT({occ_sf},{C}),"")'
    if (LSt := r.get("lease_start")):
        mask = f'{paid}*({LSt}>{asof}-{RECENT_DAYS})*({LSt}<={asof})'
        cnt, avg = RECENT["count"], RECENT["avg"]
        out[cnt] = f"SUMPRODUCT({mask})"
        if cnt in S:
            out[avg] = f'IFERROR(SUMPRODUCT({mask},{E})/{S[cnt]},"")'
            out[RECENT["vs_market"]] = f'IFERROR(SUMPRODUCT({mask}*({D}<>0),{E})/SUMPRODUCT({mask}*({D}<>0),{D})-1,"")'
            if avg in S and (ip := S.get("In-place rent, occupied units (monthly)")):
                out[RECENT["vs_others"]] = f'IFERROR({S[avg]}/(({ip}-SUMPRODUCT({mask},{E}))/(SUMPRODUCT({paid})-{S[cnt]}))-1,"")'
        from .rentroll import trade_name
        K, P = r.get("kind"), r.get("prior")
        for kind in ("New", "Renewal", "All"):
            km = mask if kind == "All" else (f'{mask}*({K}="{kind}")' if K else None)
            if km is None or trade_name(kind, "count") not in S:
                continue
            out[trade_name(kind, "count")] = f"SUMPRODUCT({km})"
            out[trade_name(kind, "avg")] = f'IFERROR(SUMPRODUCT({km},{E})/SUMPRODUCT({km}),"")'
            if P:
                pm = f"{km}*({P}>0)"
                out[trade_name(kind, "dollars")] = f'IFERROR(SUMPRODUCT({pm},{E}-{P})/SUMPRODUCT({pm}),"")'
                out[trade_name(kind, "pct")] = f'IFERROR(SUMPRODUCT({pm},{E})/SUMPRODUCT({pm},{P})-1,"")'
    if (MT := r.get("mtm")) and (LE := r.get("lease_end")):
        from .rentroll import EXP
        live = f'({G}="Occupied")*({MT}<>"Yes")'
        soon = f"{live}*({LE}>={asof})*({LE}<DATE(YEAR({asof}),MONTH({asof})+12,1))"
        out[EXP["count"]] = f"SUMPRODUCT({soon})"
        out[EXP["rent"]] = f"SUMPRODUCT({soon},{E})"
        if (ip := S.get("In-place rent, occupied units (monthly)")):
            if (x := S.get(EXP["rent"])):
                out[EXP["pct"]] = f'IFERROR({x}/{ip},"")'
            held = f'SUMIFS({E},{G},"Occupied",{MT},"Yes")+SUMPRODUCT({live}*({LE}<>"")*({LE}<{asof}),{E})'
            out[EXP["mtm_pct"]] = f'IFERROR(({held})/{ip},"")'
    if (B := r.get("balance")):
        out["Units with a balance owed"] = f'COUNTIF({B},">0")'
        out["Balances owed (total)"] = f'SUMIF({B},">0")'
        out["Prepaid / credit balances (total)"] = f'SUMIF({B},"<0")'
        out["Units owing more than one month's rent"] = f"SUMPRODUCT(({B}>{E})*({E}<>0)*({B}>0))"
    return out


def _unit_mix_tab(book: Book, ctx: Ctx) -> None:
    rr = ctx.report.rent_roll
    ws = book.sheet("Unit Mix", grid=False)
    subsidy = "subsidy" in ctx.rr
    cols = ["Floorplan", "Units", "Occupied", "Occupancy", "Avg sq ft", "Avg market rent", "Avg in-place rent (occupied)"] + (["Subsidized units"] if subsidy else [])
    cols += ["Market rent / sq ft", "In-place rent / sq ft (occupied)", "Loss-to-lease % (occupied)"]
    x = len(cols) - 2  # column of "Market rent / sq ft"
    _title_block(book, ws, ctx, "Unit mix", len(cols))
    _header_row(ws, 5, cols, {1})
    B, C, D, E, G = ctx.rr["floorplan"], ctx.rr["sqft"], ctx.rr["market"], ctx.rr["rent"], ctx.rr["status"]
    first = 6
    r = first
    for row in rr.unit_mix:
        fp = row["Floorplan"]
        book.value(ws, r, 1, fp, color=BLACK)
        if fp in ("", None):
            # A blank floorplan can't be matched by COUNTIF; show the computed values instead.
            for i, k in enumerate(cols[1:], start=2):
                book.value(ws, r, i, row.get(k), PCT if k == "Occupancy" else (COUNT if k in ("Units", "Occupied", "Subsidized units", "Avg sq ft") else MONEY))
            r += 1
            continue
        a = f"$A{r}"
        book.formula(ws, r, 2, f"COUNTIF({B},{a})", row["Units"], COUNT)
        book.formula(ws, r, 3, f'COUNTIFS({B},{a},{G},"Occupied")', row["Occupied"], COUNT)
        book.formula(ws, r, 4, f'IFERROR(C{r}/B{r},"")', row["Occupancy"], PCT)
        book.formula(ws, r, 5, f'IFERROR(AVERAGEIFS({C},{B},{a},{C},">0"),"")', row["Avg sq ft"] if row["Avg sq ft"] is not None else "", COUNT)
        book.formula(ws, r, 6, f'IFERROR(AVERAGEIFS({D},{B},{a}),"")', row["Avg market rent"] if row["Avg market rent"] is not None else "", MONEY)
        ip = row["Avg in-place rent (occupied)"]
        book.formula(ws, r, 7, f'IFERROR(AVERAGEIFS({E},{B},{a},{G},"Occupied",{E},"<>0"),"")', ip if ip is not None else "", MONEY)
        if subsidy:
            book.formula(ws, r, 8, f'SUMPRODUCT(({B}={a})*({ctx.rr["subsidy"]}<>""))', row.get("Subsidized units", 0), COUNT)
        _per_sf_cells(book, ws, r, x, ctx, f"({B}={a})", [u for u in rr.units if u.floorplan == fp])
        r += 1
    last = r - 1
    # Total / average row: same definitions as the Summary metrics
    rrm = {m.name: m.value for m in rr.result.metrics}
    ws.cell(row=r, column=1, value="Total / average").font = _font(bold=True)
    ctx.mix_total_row = r
    book.formula(ws, r, 2, f"SUM(B{first}:B{last})", len(rr.units), COUNT, bold=True)
    book.formula(ws, r, 3, f"SUM(C{first}:C{last})", rrm["Occupied units"], COUNT, bold=True)
    book.formula(ws, r, 4, f'IFERROR(C{r}/B{r},"")', rrm["Physical occupancy"], PCT, bold=True)
    sq = rrm.get("Average unit size (sq ft)")
    book.formula(ws, r, 5, f'IFERROR(SUM({C})/COUNTIF({C},">0"),"")', sq if sq is not None else "", COUNT, bold=True)
    mk = rrm.get("Average market rent")
    book.formula(ws, r, 6, f'IFERROR(SUM({D})/COUNT({D}),"")', mk if mk is not None else "", MONEY, bold=True)
    ip = rrm.get("Average in-place rent (occupied)")
    book.formula(ws, r, 7, f'IFERROR(SUMIF({G},"Occupied",{E})/SUMPRODUCT(({G}="Occupied")*({E}<>0)),"")', ip if ip is not None else "", MONEY, bold=True)
    if subsidy:
        book.formula(ws, r, 8, f"SUM(H{first}:H{last})", sum(u.subsidized for u in rr.units), COUNT, bold=True)
    _per_sf_cells(book, ws, r, x, ctx, "1", rr.units, bold=True)
    for col in range(1, len(cols) + 1):
        ws.cell(row=r, column=col).border = NOI_BORDER
    if rr.bed_mix:
        _bed_mix_table(book, ws, ctx, r + 3)
    _reno_premium_table(book, ws, ctx, r + 3 + (len(rr.bed_mix) + 5 if rr.bed_mix else 0))
    ws.freeze_panes = "B6"
    _widths(ws, [22, 9, 10, 11, 11, 15, 17] + ([12] if subsidy else []) + [13, 15, 14])


BED_MASKS = {"Studio": '({B}<>"")*({B}=0)', "1 bed": "({B}=1)", "2 bed": "({B}=2)", "3 bed": "({B}=3)", "4+ bed": "({B}>=4)",
             "Not shown": '({U}<>"")*({B}="")'}


def _bed_mix_table(book: Book, ws, ctx: Ctx, top: int) -> None:
    """Units by bedroom count, from the Beds column on the rent roll tab (read from a beds column or the floorplan names)."""
    rr = ctx.report.rent_roll
    ws.cell(row=top, column=1, value="By bedrooms").font = _font(NAVY, True, 12)
    cols = ["Bedrooms", "Units", "% of units", "Occupied", "Occupancy", "Avg sq ft", "Avg market rent", "Avg in-place rent (occupied)"]
    _header_row(ws, top + 1, cols, {1})
    U, Bd, C, D, E, G = ctx.rr["unit"], ctx.rr["beds"], ctx.rr["sqft"], ctx.rr["market"], ctx.rr["rent"], ctx.rr["status"]
    occ = f'({G}="Occupied")'
    r = top + 2
    for row in rr.bed_mix:
        mask = BED_MASKS[row["Bedrooms"]].format(B=Bd, U=U)
        book.value(ws, r, 1, row["Bedrooms"], color=BLACK)
        book.formula(ws, r, 2, f"SUMPRODUCT({mask})", row["Units"], COUNT)
        book.formula(ws, r, 3, f'IFERROR(B{r}/COUNTA({U}),"")', row["% of units"], PCT)
        book.formula(ws, r, 4, f"SUMPRODUCT({mask}*{occ})", row["Occupied"], COUNT)
        book.formula(ws, r, 5, f'IFERROR(D{r}/B{r},"")', row["Occupancy"], PCT)
        blank = lambda v: "" if v is None else v  # noqa: E731
        book.formula(ws, r, 6, f'IFERROR(SUMPRODUCT({mask}*({C}>0),{C})/SUMPRODUCT({mask}*({C}>0)),"")', blank(row["Avg sq ft"]), COUNT)
        book.formula(ws, r, 7, f'IFERROR(SUMPRODUCT({mask}*({D}<>""),{D})/SUMPRODUCT({mask}*({D}<>"")),"")', blank(row["Avg market rent"]), MONEY)
        ip = f"{mask}*{occ}*({E}<>0)"
        book.formula(ws, r, 8, f'IFERROR(SUMPRODUCT({ip},{E})/SUMPRODUCT({ip}),"")', blank(row["Avg in-place rent (occupied)"]), MONEY)
        ctx.bed_cells[row["Bedrooms"]] = (r, row)
        r += 1
    ws.cell(row=r, column=1, value="Bedrooms come from a beds column or the floorplan names (1x1, 2 BR / 2 BA, Studio). "
            "'Not shown' = the file doesn't say; see Flags.").font = _font(GREY, italic=True, size=9)
    _print_setup(ws, landscape=True)


def _reno_premium_table(book: Book, ws, ctx: Ctx, top: int) -> None:
    """Rent premium renovated units already get over classic ones, occupied units only, like for like by bedroom count
    (one 'All units' row when the file shows no bedrooms). Reads the Finish column on the rent roll tab, so units marked
    there by hand count too. The weighted premium is a reference for the Pro Forma renovation block, never used for it."""
    rr = ctx.report.rent_roll
    ws.cell(row=top, column=1, value="Renovation premium proven on the rent roll").font = _font(NAVY, True, 12)
    cols = ["Bedrooms", "Classic (occupied)", "Avg classic rent", "Renovated (occupied)", "Avg renovated rent", "Premium ($/month)", "Premium %"]
    _header_row(ws, top + 1, cols, {1})
    U, F, E, G = ctx.rr["unit"], ctx.rr["finish"], ctx.rr["rent"], ctx.rr["status"]
    occ = f'({G}="Occupied")*({E}<>0)'
    groups = [(row["Bedrooms"], BED_MASKS[row["Bedrooms"]].format(B=ctx.rr["beds"], U=U)) for row in rr.bed_mix] if rr.bed_mix else [("All units", f'({U}<>"")')]
    beds_of = lambda u, label: (label == "All units" or (u.beds is None and label == "Not shown") or (u.beds is not None and (  # noqa: E731
        (label == "Studio" and u.beds == 0) or (label == "4+ bed" and u.beds >= 4) or label == f"{int(u.beds)} bed")))
    r = top + 2
    first = r
    tot_w = tot_ren = 0.0
    for label, mask in groups:
        live = [u for u in rr.units if u.status == "occupied" and u.rent and beds_of(u, label)]
        cl = [u.rent for u in live if u.finish == "Classic"]
        rn = [u.rent for u in live if u.finish == "Renovated"]
        avg = lambda xs: sum(xs) / len(xs) if xs else ""  # noqa: E731
        prem = (avg(rn) - avg(cl)) if cl and rn else ""
        if prem != "":
            tot_w += prem * len(rn)
            tot_ren += len(rn)
        book.value(ws, r, 1, label, color=BLACK)
        for col, fin, n, a in ((2, "Classic", len(cl), avg(cl)), (4, "Renovated", len(rn), avg(rn))):
            m = f'{mask}*{occ}*({F}="{fin}")'
            book.formula(ws, r, col, f"SUMPRODUCT({m})", n, COUNT)
            book.formula(ws, r, col + 1, f'IFERROR(SUMPRODUCT({m},{E})/SUMPRODUCT({m}),"")', a, MONEY)
        book.formula(ws, r, 6, f'IF(OR(C{r}="",E{r}=""),"",E{r}-C{r})', prem, MONEY)
        book.formula(ws, r, 7, f'IF(F{r}="","",F{r}/C{r})', prem / avg(cl) if prem != "" else "", PCT)
        r += 1
    ws.cell(row=r, column=1, value="Weighted premium (by renovated units)").font = _font(bold=True)
    w = tot_w / tot_ren if tot_ren else ""
    book.formula(ws, r, 6, f'IFERROR(SUMPRODUCT(F{first}:F{r - 1},D{first}:D{r - 1})/SUMPRODUCT((F{first}:F{r - 1}<>"")*D{first}:D{r - 1}),"")', w, MONEY, bold=True)
    for col in range(1, 8):
        ws.cell(row=r, column=col).border = TOTAL_BORDER
    ctx.reno_cell = f"'Unit Mix'!$F${r}"
    ctx.reno_cache = w  # type: ignore[attr-defined]
    ws.cell(row=r + 1, column=1, value=(
        "Occupied units only, renovated vs classic within the same bedroom count. Finish comes from a renovated / finish column or a "
        "plain word in the floorplan name ('A1 Renovated', 'B2 Classic'); a code like 'A1R' is never guessed. Mark units yourself in the "
        "Finish column of the Rent Roll tab and this updates. In-place rents mix old and new leases, so check recent leases before relying on it.")
    ).font = _font(GREY, italic=True, size=9)


def _per_sf_cells(book: Book, ws, r: int, col: int, ctx: Ctx, rows: str, units: list, bold: bool = False) -> None:
    """Market rent / sq ft, in-place rent / sq ft and loss-to-lease % for the units picked by `rows` (an array test)."""
    C, D, E, G = ctx.rr["sqft"], ctx.rr["market"], ctx.rr["rent"], ctx.rr["status"]
    mk = [u for u in units if u.sqft and u.market_rent is not None]
    ip = [u for u in units if u.status == "occupied" and u.sqft and u.rent]
    lt = [u for u in units if u.status == "occupied" and u.rent and u.market_rent]
    ratio = lambda a, b: a / b if b else ""  # noqa: E731
    m_mask, i_mask, l_mask = f'{rows}*({C}>0)*({D}<>"")', f'{rows}*({G}="Occupied")*({C}>0)*({E}<>0)', f'{rows}*({G}="Occupied")*({E}<>0)*({D}<>0)'
    book.formula(ws, r, col, f'IFERROR(SUMPRODUCT({m_mask},{D})/SUMPRODUCT({m_mask},{C}),"")',
                 ratio(sum(u.market_rent for u in mk), sum(u.sqft for u in mk)), MONEY2, bold=bold)
    book.formula(ws, r, col + 1, f'IFERROR(SUMPRODUCT({i_mask},{E})/SUMPRODUCT({i_mask},{C}),"")',
                 ratio(sum(u.rent for u in ip), sum(u.sqft for u in ip)), MONEY2, bold=bold)
    book.formula(ws, r, col + 2, f'IFERROR(SUMPRODUCT({l_mask},{D}-{E})/SUMPRODUCT({l_mask},{D}),"")',
                 ratio(sum(u.market_rent - u.rent for u in lt), sum(u.market_rent for u in lt)), PCT, bold=bold)


def _expirations_tab(book: Book, ctx: Ctx) -> None:
    """Occupied leases by the month they end, counted with COUNTIFS on the rent roll tab from the as-of date on the
    Summary. Change the as-of date there and the schedule re-buckets."""
    rr = ctx.report.rent_roll
    ws = book.sheet("Lease Expirations", grid=False)
    _title_block(book, ws, ctx, "Lease expirations (occupied units, from the as-of date)", 7)
    _header_row(ws, 5, ["Period", "Leases expiring", "% of occupied", "Cumulative %", "In-place rent expiring (monthly)",
                        "% of in-place rent", "Cumulative % of rent"], {1})
    G, J, M, E = ctx.rr["status"], ctx.rr["lease_end"], ctx.rr["mtm"], ctx.rr["rent"]
    ip_ref = ctx.summary_cell.get("In-place rent, occupied units (monthly)")
    total_rent = sum(e["Rent"] for e in rr.expirations)
    rent_running = 0.0
    asof = "'Summary'!$B$6"
    live = f'{G},"Occupied",{M},"<>Yes"'  # occupied, not marked month-to-month
    first = 6
    occ_ref = ctx.summary_cell.get("Occupied units")
    occupied = sum(e["Leases"] for e in rr.expirations)
    running = 0
    y, mo = rr.as_of.year, rr.as_of.month
    month_i = 0
    for i, e in enumerate(rr.expirations):
        r = first + i
        p = e["Period"]
        if p == "Expired / month-to-month":
            book.value(ws, r, 1, p, color=BLACK)
            f = f'COUNTIFS({G},"Occupied",{M},"Yes")+COUNTIFS({live},{J},"<"&{asof})'
            fr = f'SUMIFS({E},{G},"Occupied",{M},"Yes")+SUMIFS({E},{live},{J},"<"&{asof})'
        elif p == "12+ months":
            book.value(ws, r, 1, p, color=BLACK)
            f = f'COUNTIFS({live},{J},">="&DATE(YEAR({asof}),MONTH({asof})+12,1))'
            fr = f'SUMIFS({E},{live},{J},">="&DATE(YEAR({asof}),MONTH({asof})+12,1))'
        elif p == "No lease end date":
            book.value(ws, r, 1, p, color=BLACK)
            f = f'COUNTIFS({live},{J},"")'
            fr = f'SUMIFS({E},{live},{J},"")'
        else:
            yy, mm = y + (mo - 1 + month_i) // 12, (mo - 1 + month_i) % 12 + 1
            assert p == f"{yy}-{mm:02d}", p
            book.formula(ws, r, 1, f"DATE(YEAR({asof}),MONTH({asof})+{month_i},1)", date(yy, mm, 1), "mmm yyyy").alignment = Alignment(horizontal="left")
            lower = asof if month_i == 0 else f"A{r}"
            f = f'COUNTIFS({live},{J},">="&{lower},{J},"<"&DATE(YEAR(A{r}),MONTH(A{r})+1,1))'
            fr = f'SUMIFS({E},{live},{J},">="&{lower},{J},"<"&DATE(YEAR(A{r}),MONTH(A{r})+1,1))'
            month_i += 1
        book.formula(ws, r, 2, f, e["Leases"], COUNT)
        book.formula(ws, r, 5, fr, e["Rent"], MONEY)
        rent_running += e["Rent"]
        if ip_ref:
            book.formula(ws, r, 6, f'IFERROR(E{r}/{ip_ref},"")', e["Rent"] / total_rent if total_rent else "", PCT)
            book.formula(ws, r, 7, f'IFERROR(SUM(E${first}:E{r})/{ip_ref},"")', rent_running / total_rent if total_rent else "", PCT)
        running += e["Leases"]
        if occ_ref:
            book.formula(ws, r, 3, f'IFERROR(B{r}/{occ_ref},"")', e["Leases"] / occupied if occupied else "", PCT)
            book.formula(ws, r, 4, f'IFERROR(SUM(B${first}:B{r})/{occ_ref},"")', running / occupied if occupied else "", PCT)
    r = first + len(rr.expirations)
    ws.cell(row=r, column=1, value="Total (equals occupied units)").font = _font(bold=True)
    book.formula(ws, r, 2, f"SUM(B{first}:B{r - 1})", occupied, COUNT, bold=True)
    if occ_ref:
        book.formula(ws, r, 3, f'IF(B{r}={occ_ref},"Ties to occupied units","CHECK: differs from occupied units")', "Ties to occupied units" if occupied == rr.result.metric("Occupied units") else "CHECK: differs from occupied units")
    book.formula(ws, r, 5, f"SUM(E{first}:E{r - 1})", total_rent, MONEY, bold=True)
    if ip_ref:
        ip = rr.result.metric("In-place rent, occupied units (monthly)") or 0
        book.formula(ws, r, 6, f'IF(ABS(E{r}-{ip_ref})<0.01,"Ties to in-place rent","CHECK: differs from in-place rent")',
                     "Ties to in-place rent" if abs(total_rent - ip) < 0.01 else "CHECK: differs from in-place rent")
    for col in range(1, 8):
        ws.cell(row=r, column=col).border = TOTAL_BORDER
    # The first row split: marked month-to-month vs past the lease end date (holdover).
    split = rr.expirations[0]
    s0 = r + 2
    ws.cell(row=s0, column=1, value="Expired / month-to-month, split").font = _font(NAVY, True)
    book.value(ws, s0 + 1, 1, "Marked month-to-month", color=BLACK)
    book.formula(ws, s0 + 1, 2, f'COUNTIFS({G},"Occupied",{M},"Yes")', split.get("Month-to-month", 0), COUNT)
    book.formula(ws, s0 + 1, 5, f'SUMIFS({E},{G},"Occupied",{M},"Yes")', split.get("Month-to-month rent", 0), MONEY)
    book.value(ws, s0 + 2, 1, "Past lease end (holdover)", color=BLACK)
    book.formula(ws, s0 + 2, 2, f'COUNTIFS({live},{J},"<"&{asof})', split.get("Holdover", 0), COUNT)
    book.formula(ws, s0 + 2, 5, f'SUMIFS({E},{live},{J},"<"&{asof})', split.get("Holdover rent", 0), MONEY)
    ws.cell(row=s0 + 4, column=1, value="Counted from the lease end dates on the rent roll tab, from the as-of date on the Summary tab. Expired and month-to-month leases come first. "
            "Rent is each lease's in-place rent (monthly), so the rent column shows how much rent rolls each month.").font = _font(GREY, italic=True)
    ws.freeze_panes = "A6"
    _widths(ws, [30, 16, 15, 15, 18, 16, 16])
    _print_setup(ws, landscape=False)


# ---------- T-12 ----------

def _mapped_tab(book: Book, ctx: Ctx) -> None:
    t = ctx.report.t12
    ws = book.sheet(MAP_SHEET)
    n = len(t.month_labels)
    P = t.period
    cols = ["Line item (as in file)", "Account", "Category", "Section"] + t.month_labels + [f"{P} (sum of months)", "File total", "Source row", "Mapped because", f"{P} minus file total",
                                                                                   "Other income type"]
    _header_row(ws, 1, cols)
    m_first, m_last = get_column_letter(5), get_column_letter(4 + n)
    TC, FC = 5 + n, 6 + n  # sum of months, file total (17 and 18 on a T-12)
    tl, fl = get_column_letter(TC), get_column_letter(FC)
    for r, it in enumerate(t.items, start=2):
        cat = CATEGORY_NAMES[it.category] if it.category else "NOT MAPPED"
        book.value(ws, r, 1, it.label, color=BLACK)
        book.value(ws, r, 2, it.account or None, color=GREY)
        book.value(ws, r, 3, cat, color=BLACK)
        book.value(ws, r, 4, it.section or "", color=GREY)
        for i, v in enumerate(it.months):
            book.value(ws, r, 5 + i, v, MONEY)
        book.formula(ws, r, TC, f"SUM({m_first}{r}:{m_last}{r})", it.total, MONEY)
        book.value(ws, r, FC, it.file_total, MONEY)
        book.value(ws, r, TC + 2, it.row_ref, color=GREY)
        book.value(ws, r, TC + 3, it.reason, color=GREY)
        book.formula(ws, r, TC + 4, f'IF({fl}{r}="","",{tl}{r}-{fl}{r})', "" if it.file_total is None else it.total - it.file_total, MONEY)
        if it.category == "other_income":
            book.value(ws, r, TC + 5, OTHER_TYPE_NAMES[other_income_type(it.label)], color=BLACK)
        if it.category is None or it.category.startswith("unmapped"):
            for c in range(1, len(cols) + 1):
                ws.cell(row=r, column=c).fill = SEV_FILL["warning"]
    last = len(t.items) + 1
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"
    _widths(ws, [34, 10, 30, 9] + [11] * n + [14, 13, 18, 30, 12, 34])
    _print_setup(ws)


def _os_rows(t) -> tuple[list[str], list[str]]:
    present = {it.category for it in t.items if it.category}
    inc = [k for k, _, g in CATEGORIES if g == "income" and (not k.startswith("unmapped") or k in present)]
    exp = [k for k, _, g in CATEGORIES if g == "expense" and (not k.startswith("unmapped") or k in present)]
    return inc, exp


def _operating_statement_tab(book: Book, ctx: Ctx) -> None:
    """Category x month operating statement. Every cell is a SUMIF over the mapped line items."""
    rep = ctx.report
    t = rep.t12
    ws = book.sheet(OS_SHEET, grid=False)
    units = len(rep.rent_roll.units) if rep.rent_roll else None
    units_ref = ctx.summary_cell.get("Total units")
    n = len(t.month_labels)
    P, A, factor = t.period, t.annual, t.factor
    partial = n != 12
    # Short statements get one more column: the months x 12/n, labeled as annualized. A T-12 keeps its columns where they always were.
    cols = ["Category", "Lines"] + t.month_labels + [P] + ([f"{A} (x 12/{n})"] if partial else []) + ["T-3 annualized"] + ([f"Per unit ({A})"] if units_ref else []) + ["% of total income"]
    ncols = len(cols)
    cols += [f"% of GPR ({P})", "% of GPR (T-3)"]  # income lines only: losses and other income measured against GPR
    GP, GP3 = ncols + 1, ncols + 2
    _title_block(book, ws, ctx, f"Operating statement ({P}, mapped to standard categories)", ncols)
    _header_row(ws, 5, cols, {1})
    month_cols = [get_column_letter(3 + i) for i in range(n)]
    TOTI = 3 + n
    ANNI = TOTI + 1 if partial else TOTI
    T3I = ANNI + 1
    PUI = T3I + 1
    T12C, ANNC, T3C = get_column_letter(TOTI), get_column_letter(ANNI), get_column_letter(T3I)
    PUC = get_column_letter(PUI) if units_ref else None
    last3 = f"{month_cols[max(0, n - 3)]}{{r}}:{month_cols[-1]}{{r}}"
    ctx.os_month_cols, ctx.os_t12_col, ctx.os_t3_col, ctx.os_total_col = month_cols, ANNC, T3C, T12C
    last = len(t.items) + 1
    cat_rng = f"{q(MAP_SHEET)}!$C$2:$C${last}"

    by_cat: dict[str, list] = {}
    for it in t.items:
        if it.category:
            by_cat.setdefault(it.category, []).append(it)
    month_sum = {k: [sum(it.months[i] for it in its) for i in range(n)] for k, its in by_cat.items()}
    zero = [0.0] * n
    row_values: dict[int, tuple[float, float]] = {}  # row -> (yearly figure: T-12 or annualized, T-3 annualized)
    income_t12 = sum(sum(month_sum.get(k, zero)) for k, _, g in CATEGORIES if g == "income")
    gpr = month_sum.get("gpr", zero)
    gpr_t12, gpr_t3 = sum(gpr), sum(gpr[-3:]) * 4

    def line(r: int, label: str, months: list[float], fmls: list[str] | None, lines: tuple[str, int] | None, bold: bool = False, border: Border | None = None,
             pct_of: tuple[str, float] | None = None, of_gpr: bool = False) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        if lines:
            book.formula(ws, r, 2, lines[0], lines[1], COUNT)
        for i, col in enumerate(month_cols):
            book.formula(ws, r, 3 + i, fmls[i], months[i], MONEY, bold=bold)
        total = sum(months)
        row_values[r] = (total * factor, sum(months[-3:]) * 4)
        book.formula(ws, r, TOTI, f"SUM({month_cols[0]}{r}:{month_cols[-1]}{r})", total, MONEY, bold=bold)
        if partial:
            book.formula(ws, r, ANNI, f"{T12C}{r}*12/{n}", total * factor, MONEY, bold=bold)
        book.formula(ws, r, T3I, f"SUM({last3.format(r=r)})*4", sum(months[-3:]) * 4, MONEY, bold=bold)
        if PUC:
            book.formula(ws, r, PUI, f'IFERROR({ANNC}{r}/{units_ref},"")', total * factor / units if units else "", MONEY, bold=bold)
        if pct_of:
            ref, base = pct_of
            book.formula(ws, r, ncols, f'IFERROR({T12C}{r}/{ref},"")', total / base if base else "", PCT, bold=bold)
        if of_gpr:
            book.formula(ws, r, GP, f'IFERROR({T12C}{r}/${T12C}$__GPR__,"")', total / gpr_t12 if gpr_t12 else "", PCT, bold=bold)
            book.formula(ws, r, GP3, f'IFERROR({T3C}{r}/${T3C}$__GPR__,"")', sum(months[-3:]) * 4 / gpr_t3 if gpr_t3 else "", PCT, bold=bold)
        if border:
            for c in range(1, GP3 + 1):
                ws.cell(row=r, column=c).border = border

    inc_keys, exp_keys = _os_rows(t)
    r = 6

    def section(title: str, keys: list[str], total_label: str, total_key: str) -> int:
        nonlocal r
        c = ws.cell(row=r, column=1, value=title)
        c.font, c.fill = _font(NAVY, True), SECTION_FILL
        for col in range(2, ncols + 1):
            ws.cell(row=r, column=col).fill = SECTION_FILL
        r += 1
        cat_rows: list[int] = []
        income = total_key == "income"
        nri_keys = [k for k in keys if k == "gpr" or k in DEDUCTIONS]
        for k in keys:
            ctx.os_row[k] = r
            a = f"$A{r}"
            fmls = [f"SUMIF({cat_rng},{a},{q(MAP_SHEET)}!{get_column_letter(5 + i)}$2:{get_column_letter(5 + i)}${last})" for i in range(n)]
            line(r, CATEGORY_NAMES[k], month_sum.get(k, zero), fmls, (f"COUNTIF({cat_rng},{a})", len(by_cat.get(k, []))),
                 pct_of=(f"${T12C}$__INC__", income_t12), of_gpr=income)
            cat_rows.append(r)
            r += 1
            if income and nri_keys and k == nri_keys[-1] and "gpr" in nri_keys:
                # Net rental income: rent actually earned after losses, before other income.
                nri_rows = [ctx.os_row[x] for x in nri_keys]
                ctx.os_row["net_rental_income"] = r
                line(r, "Net rental income", [sum(month_sum.get(x, zero)[i] for x in nri_keys) for i in range(n)],
                     [f"SUM({','.join(f'{col}{n}' for n in nri_rows)})" for col in month_cols], None, bold=True, border=TOTAL_BORDER,
                     pct_of=(f"${T12C}$__INC__", income_t12), of_gpr=True)
                ws.cell(row=r, column=1).font = _font(bold=True, italic=True)
                r += 1
        tot = [sum(month_sum.get(k, zero)[i] for k in keys) for i in range(n)]
        ctx.os_row[total_key] = r
        line(r, total_label, tot, [f"SUM({','.join(f'{col}{n}' for n in cat_rows)})" for col in month_cols], None, bold=True, border=TOTAL_BORDER,
             pct_of=(f"${T12C}$__INC__", income_t12), of_gpr=income)
        r += 2
        return r

    section("Income", inc_keys, "Total income", "income")
    section("Operating expenses", exp_keys, "Total operating expenses", "expense")
    inc_m = [sum(month_sum.get(k, zero)[i] for k in inc_keys) for i in range(n)]
    exp_m = [sum(month_sum.get(k, zero)[i] for k in exp_keys) for i in range(n)]
    ctx.os_row["noi"] = r
    ir, er = ctx.os_row["income"], ctx.os_row["expense"]
    line(r, "Net operating income", [inc_m[i] - exp_m[i] for i in range(n)], [f"{col}{ir}-{col}{er}" for col in month_cols], None, bold=True,
         border=NOI_BORDER, pct_of=(f"${T12C}$__INC__", income_t12))
    r += 2
    one_time = [it for it in t.items if it.category == "one_time"]
    if one_time:
        # Lines the user set aside as one-time: shown here, left out of NOI, added back only in the tie-out below.
        c = ws.cell(row=r, column=1, value="One-time items you set aside (in the file's totals, not in NOI)")
        c.font, c.fill = _font(NAVY, True), SECTION_FILL
        for col in range(2, ncols + 1):
            ws.cell(row=r, column=col).fill = SECTION_FILL
        r += 1
        a = f'"{CATEGORY_NAMES["one_time"]}"'
        sec_rng = f"{q(MAP_SHEET)}!$D$2:$D${last}"
        for side, label in (("income", "One-time income"), ("expense", "One-time expenses")):
            its = [it for it in one_time if it.section == side]
            ctx.os_row[f"one_time_{side}"] = r
            line(r, label, [sum(it.months[i] or 0.0 for it in its) for i in range(n)],
                 [f'SUMIFS({q(MAP_SHEET)}!{get_column_letter(5 + i)}$2:{get_column_letter(5 + i)}${last},{cat_rng},{a},{sec_rng},"{side}")' for i in range(n)],
                 (f'COUNTIFS({cat_rng},{a},{sec_rng},"{side}")', len(its)))
            r += 1
        r += 1
    c = ws.cell(row=r, column=1, value="Below NOI (not in NOI)")
    c.font, c.fill = _font(NAVY, True), SECTION_FILL
    for col in range(2, ncols + 1):
        ws.cell(row=r, column=col).fill = SECTION_FILL
    r += 1
    ctx.os_row["below_line"] = r
    a = f"$A{r}"
    line(r, CATEGORY_NAMES["below_line"], month_sum.get("below_line", zero),
         [f"SUMIF({cat_rng},{a},{q(MAP_SHEET)}!{get_column_letter(5 + i)}$2:{get_column_letter(5 + i)}${last})" for i in range(n)],
         (f"COUNTIF({cat_rng},{a})", len(by_cat.get("below_line", []))))
    r += 1
    not_mapped = [it for it in t.items if it.category is None]
    if not_mapped:
        ws.cell(row=r, column=1, value="Not mapped (left out of NOI; see Flags)").font = _font(bold=False, color="B91C1C")
        book.formula(ws, r, 2, f'COUNTIF({cat_rng},"NOT MAPPED")', len(not_mapped), COUNT)
        mq = get_column_letter(5 + n)  # sum-of-months column on the mapped tab
        book.formula(ws, r, TOTI, f'SUMIF({cat_rng},"NOT MAPPED",{q(MAP_SHEET)}!${mq}$2:${mq}${last})', sum(it.total for it in not_mapped), MONEY)
        r += 1

    ctx.os_vals = {k: row_values[row] for k, row in ctx.os_row.items()}

    # Fix up the "% of total income" and "% of GPR" references now that those rows are known.
    gpr_row = ctx.os_row.get("gpr")
    for row in ws.iter_rows(min_row=6, max_row=r, min_col=ncols, max_col=GP3):
        for cell in row:
            if isinstance(cell.value, str) and "__INC__" in cell.value:
                cell.value = cell.value.replace("__INC__", str(ir))
            if isinstance(cell.value, str) and "__GPR__" in cell.value:
                cell.value = cell.value.replace("__GPR__", str(gpr_row)) if gpr_row else None

    # Tie-out to the file's own printed totals
    r += 1
    c = ws.cell(row=r, column=1, value="Tie-out to the file's printed totals")
    c.font, c.fill = _font(NAVY, True), SECTION_FILL
    for col in range(2, ncols + 1):
        ws.cell(row=r, column=col).fill = SECTION_FILL
    r += 1
    tie_cols = {"File says": 3, "Mapped total": 5, "Difference": 7, "Result": 9, "File cell": 11}  # two month columns each
    for h, col in tie_cols.items():
        c = ws.cell(row=r, column=col, value=h)
        c.font, c.alignment = _font(bold=True), Alignment(horizontal="right" if col < 9 else "left", indent=0 if col < 9 else 1)
        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + 1)
    r += 1
    ot_inc = sum(it.total for it in t.items if it.category == "one_time" and it.section == "income")
    ot_exp = sum(it.total for it in t.items if it.category == "one_time" and it.section == "expense")
    computed = {"income": sum(inc_m) + ot_inc, "expense": sum(exp_m) + ot_exp, "noi": sum(inc_m) - sum(exp_m) + ot_inc - ot_exp}
    oti, ote = ctx.os_row.get("one_time_income"), ctx.os_row.get("one_time_expense")
    add_back = {"income": f"+{T12C}{oti}" if oti else "", "expense": f"+{T12C}{ote}" if ote else "",
                "noi": (f"+{T12C}{oti}-{T12C}{ote}" if oti else "")}
    if oti:
        ws.cell(row=r - 1, column=13, value="Mapped total adds back the one-time items set aside above").font = _font(GREY, italic=True)
    for key, label in (("income", "Total income"), ("expense", "Total operating expenses"), ("noi", "Net operating income")):
        ws.cell(row=r, column=1, value=label)
        if key in t.printed_totals:
            ft, ref = t.printed_totals[key]
            book.value(ws, r, 3, ft, MONEY2)
            book.formula(ws, r, 5, f"{T12C}{ctx.os_row[key]}{add_back[key]}", computed[key], MONEY2)
            book.formula(ws, r, 7, f"E{r}-C{r}", computed[key] - ft, MONEY2)
            book.formula(ws, r, 9, f'IF(ABS(G{r})<=1,"Ties","DOES NOT TIE")', "Ties" if abs(ft - computed[key]) <= 1.0 else "DOES NOT TIE")
            book.value(ws, r, 11, ref, color=GREY)
            for col in (3, 5, 7, 9, 11):
                ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + 1)
                if col >= 9:
                    ws.cell(row=r, column=col).alignment = Alignment(horizontal="left", indent=1)
        else:
            ws.cell(row=r, column=3, value="Not printed in the file").font = _font(GREY, italic=True)
        r += 1
    ws.conditional_formatting.add(f"I{r - 3}:I{r - 1}", CellIsRule(operator="equal", formula=['"DOES NOT TIE"'], fill=SEV_FILL["error"], font=Font(color="B91C1C", bold=True)))
    note = "T-3 annualized = last 3 months x 4. Months run oldest to newest. Category totals are SUMIFs over the 'T-12 (mapped)' tab: re-categorize a line there and this statement updates."
    if partial:
        note = (f"This is a {n}-month statement, not a full T-12. {A} = the {n} months x 12/{n}: seasonal lines (utilities, snow, turnover, "
                "taxes and insurance paid in lumps) can make it wrong. Get the full 12 months before relying on it. ") + note
    ws.cell(row=r + 1, column=1, value=note).font = _font(GREY, italic=True)
    _other_income_table(book, ws, ctx, r + 3, by_cat.get("other_income", []), units)
    ws.freeze_panes = "C6"
    _widths(ws, [40, 7] + [11] * n + [13] + ([15] if partial else []) + [14] + ([13] if PUC else []) + [11, 11, 11])
    _print_setup(ws)


def _other_income_table(book: Book, ws, ctx: Ctx, top: int, items: list, units: int | None) -> None:
    """Other income by type (RUBS, parking, pet, fees ...), SUMIFs over the "Other income type" column of the mapped tab,
    plus utility recovery: RUBS as a % of the utilities expense. Types come from each line's label; retype a line on the
    mapped tab and this follows. Lines with no type show as the difference to the Other income total."""
    t = ctx.report.t12
    n = len(t.month_labels)
    P, A, factor = t.period, t.annual, t.factor
    last = len(t.items) + 1
    TC = 5 + n
    typ = f"{q(MAP_SHEET)}!${get_column_letter(TC + 5)}$2:${get_column_letter(TC + 5)}${last}"
    rng = lambda col: f"{q(MAP_SHEET)}!${col}$2:${col}${last}"  # noqa: E731
    T12C, T3C = ctx.os_total_col, ctx.os_t3_col
    oi_row = ctx.os_row.get("other_income")
    c = ws.cell(row=top, column=1, value="Other income by type")
    c.font, c.fill = _font(NAVY, True), SECTION_FILL
    for col in range(2, 9):
        ws.cell(row=top, column=col).fill = SECTION_FILL
    heads = ["Type", "Lines", P, A if n != 12 else "Annual", "T-3 annualized", "Per unit per month", "% of other income"]
    for i, h in enumerate(heads, start=1):
        cc = ws.cell(row=top + 1, column=i if i == 1 else i + 1, value=h)
        cc.font, cc.alignment = _font(bold=True), Alignment(horizontal="left" if i == 1 else "right", wrap_text=True)
    total = {k: 0.0 for k in OTHER_TYPE_NAMES}
    last3 = {k: 0.0 for k in OTHER_TYPE_NAMES}
    count = {k: 0 for k in OTHER_TYPE_NAMES}
    for it in items:
        k = other_income_type(it.label)
        total[k] += it.total
        last3[k] += sum(it.months[-3:]) * 4
        count[k] += 1
    m3 = [get_column_letter(5 + i) for i in range(max(0, n - 3), n)]
    oi_total = sum(total.values())
    r = top + 2
    first = r
    units_ref = ctx.summary_cell.get("Total units")
    for k, name in OTHER_TYPE_NAMES.items():
        ws.cell(row=r, column=1, value=name)
        a = f"$A{r}"
        book.formula(ws, r, 3, f"COUNTIF({typ},{a})", count[k], COUNT)
        book.formula(ws, r, 4, f"SUMIF({typ},{a},{rng(get_column_letter(TC))})", total[k], MONEY)
        book.formula(ws, r, 5, f"D{r}*{12 / n!r}" if n != 12 else f"D{r}", total[k] * factor, MONEY)
        book.formula(ws, r, 6, "(" + "+".join(f"SUMIF({typ},{a},{rng(col)})" for col in m3) + ")*4", last3[k], MONEY)
        if units_ref:
            book.formula(ws, r, 7, f'IFERROR(E{r}/{units_ref}/12,"")', total[k] * factor / units / 12 if units else "", MONEY2)
        book.formula(ws, r, 8, f'IFERROR(D{r}/D${first + len(OTHER_TYPE_NAMES) + 1},"")', total[k] / oi_total if oi_total else "", PCT)
        r += 1
    ws.cell(row=r, column=1, value="No type set (retype on the T-12 (mapped) tab)").font = _font(GREY, italic=True)
    if oi_row:
        book.formula(ws, r, 4, f"{T12C}{oi_row}-SUM(D{first}:D{r - 1})", 0.0, MONEY)
        book.formula(ws, r, 6, f"{T3C}{oi_row}-SUM(F{first}:F{r - 1})", 0.0, MONEY)
    r += 1
    ws.cell(row=r, column=1, value="Total other income").font = _font(bold=True)
    book.formula(ws, r, 3, f"SUM(C{first}:C{r - 2})", sum(count.values()), COUNT, bold=True)
    for col, v in ((4, oi_total), (5, oi_total * factor), (6, sum(last3.values()))):
        L = get_column_letter(col)
        book.formula(ws, r, col, f"SUM({L}{first}:{L}{r - 1})", v, MONEY, bold=True)
    for col in range(1, 9):
        ws.cell(row=r, column=col).border = TOTAL_BORDER
    r += 1
    ut = ctx.os_row.get("utilities")
    ws.cell(row=r, column=1, value="Utility recovery (RUBS / utilities expense)")
    u_exp = ctx.os_vals.get("utilities", (0.0, 0.0))[0] / factor if ut else 0.0
    if ut:
        book.formula(ws, r, 4, f'IFERROR(D{first}/{T12C}{ut},"")', total["utility_reimb"] / u_exp if u_exp else "", PCT)
        book.formula(ws, r, 6, f'IFERROR(F{first}/{T3C}{ut},"")',
                     last3["utility_reimb"] / ctx.os_vals["utilities"][1] if ctx.os_vals["utilities"][1] else "", PCT)
    ws.cell(row=r + 1, column=1, value=(
        "Types are read from each line's label (first match: RUBS, parking, pet, storage, technology, laundry, fees). "
        "Fees and one-time items are often haircut in underwriting; RUBS is usually judged against the utilities it recovers.")
    ).font = _font(GREY, italic=True)


def _t12_formulas(ctx: Ctx) -> dict[str, str]:
    if not ctx.os_row:
        return {}
    S = ctx.summary_local
    t = ctx.report.t12
    P, A = t.period, t.annual
    o = f"{q(OS_SHEET)}!"
    ir, er, nr = ctx.os_row["income"], ctx.os_row["expense"], ctx.os_row["noi"]
    T, ANN, T3 = ctx.os_total_col, ctx.os_t12_col, ctx.os_t3_col
    out = {
        f"Total income ({P})": f"{o}${T}${ir}",
        f"Total operating expenses ({P})": f"{o}${T}${er}",
        f"NOI ({P})": f"{o}${T}${nr}",
        f"Total income ({A})": f"{o}${ANN}${ir}",
        f"Total operating expenses ({A})": f"{o}${ANN}${er}",
        f"NOI ({A})": f"{o}${ANN}${nr}",
        "Total income (T-3 annualized)": f"{o}${T3}${ir}",
        "Total operating expenses (T-3 annualized)": f"{o}${T3}${er}",
        "NOI (T-3 annualized)": f"{o}${T3}${nr}",
        f"Below-NOI items ({P})": f"{o}${T}${ctx.os_row['below_line']}",
    }
    if "net_rental_income" in ctx.os_row:
        nri = ctx.os_row["net_rental_income"]
        out[f"Net rental income ({P})"] = f"{o}${T}${nri}"
        out[f"Net rental income ({A})"] = f"{o}${ANN}${nri}"
        out["Net rental income (T-3 annualized)"] = f"{o}${T3}${nri}"
    inc, opx = f"Total income ({P})", f"Total operating expenses ({P})"
    if inc in S and opx in S:
        out[f"Expense ratio ({P})"] = f'IF({S[inc]}=0,"",{S[opx]}/{S[inc]})'
    if (u := S.get("Total units")):
        if f"NOI ({A})" in S:
            out[f"NOI per unit ({A})"] = f'IFERROR({S[f"NOI ({A})"]}/{u},"")'
        if f"Total operating expenses ({A})" in S:
            out[f"Operating expenses per unit ({A})"] = f'IFERROR({S[f"Total operating expenses ({A})"]}/{u},"")'
    return out


# ---------- reconciliation ----------

def _reconciliation_tab(book: Book, ctx: Ctx) -> None:
    rep = ctx.report
    th = rep.thresholds
    GPR_TOLERANCE, VACANCY_TOLERANCE_PTS = th["recon_gpr_tolerance"], th["recon_vacancy_tolerance_pts"]
    NON_REVENUE_TOLERANCE_PTS, NET_RENT_TOLERANCE, CLOSE_SHARE = th["recon_non_revenue_tolerance_pts"], th["recon_net_rent_tolerance"], th["recon_close_share"]
    ws = book.sheet("Reconciliation", grid=False)
    cols = ["Check", "Rent roll", "T-12", "Difference", "Tolerance", "Result", "How it was computed"]
    _title_block(book, ws, ctx, "Rent roll vs T-12", len(cols))
    _header_row(ws, 5, cols, {1, 6, 7})
    o = f"{q(OS_SHEET)}!"
    last_m = ctx.os_month_cols[-1] if ctx.os_month_cols else None
    last_label = rep.t12.month_labels[-1]
    S = ctx.summary_cell
    D, G = ctx.rr["market"], ctx.rr["status"]
    for i, c in enumerate(rep.checks):
        r = 6 + i
        book.value(ws, r, 1, c.name, color=BLACK)
        book.value(ws, r, 7, c.basis, color=GREY)
        fmt = PCT if c.is_pct else MONEY
        rr_f = t_f = tol = None
        gpr_last = f"{o}${last_m}${ctx.os_row['gpr']}" if last_m else None
        if c.name.startswith(f"Gross potential rent: {rep.t12.annual} vs"):
            rr_f, t_f, tol = S.get("Market rent, all units (annual GPR)"), f"{o}${ctx.os_t12_col}${ctx.os_row['gpr']}", GPR_TOLERANCE
            diff_f = f'IFERROR((C{r}-B{r})/B{r},"")'
        elif c.name.startswith(f"Gross potential rent: {last_label} vs"):
            rr_f, t_f, tol = S.get("Market rent, all units (monthly)"), gpr_last, GPR_TOLERANCE
            diff_f = f'IFERROR((C{r}-B{r})/B{r},"")'
        elif c.name.startswith("Vacancy: "):
            rr_f = f'IFERROR(SUMIF({G},"Vacant",{D})/SUM({D}),"")'
            t_f, tol = f'IFERROR(-{o}${last_m}${ctx.os_row["vacancy"]}/{gpr_last},"")', VACANCY_TOLERANCE_PTS
            diff_f = f'IF(OR(B{r}="",C{r}=""),"",C{r}-B{r})'
        elif c.name.startswith("Non-revenue units: "):
            rr_f = f'IFERROR(SUMIF({G},"Non-revenue",{D})/SUM({D}),"")'
            t_f, tol = f'IF({gpr_last}=0,"",-{o}${last_m}${ctx.os_row["non_revenue_units"]}/{gpr_last})', NON_REVENUE_TOLERANCE_PTS
            diff_f = f'IF(OR(B{r}="",C{r}=""),"",C{r}-B{r})'
        elif c.name.startswith("Net rental income: ") and "net_rental_income" in ctx.os_row and last_m:
            rr_f, t_f, tol = S.get("In-place rent, occupied units (monthly)"), f"{o}${last_m}${ctx.os_row['net_rental_income']}", NET_RENT_TOLERANCE
            diff_f = f'IFERROR((C{r}-B{r})/B{r},"")'
        if rr_f and t_f and c.result != "n/a":
            book.formula(ws, r, 2, rr_f, c.rent_roll, fmt)
            book.formula(ws, r, 3, t_f, c.t12 if c.t12 is not None else "", fmt)
            book.formula(ws, r, 4, diff_f, c.difference if c.difference is not None else "", PCT_DIFF)
            book.value(ws, r, 5, tol, PCT)
            book.formula(ws, r, 6, f'IF(D{r}="","CHECK",IF(ROUND(ABS(D{r}),6)>E{r},"CHECK",IF(ROUND(ABS(D{r}),6)>{CLOSE_SHARE}*E{r},"CLOSE","OK")))', c.result.upper())
            ctx.recon_diff.append(f"'Reconciliation'!$D${r}")
        else:
            book.value(ws, r, 2, c.rent_roll, fmt)
            book.value(ws, r, 3, c.t12, fmt)
            book.value(ws, r, 4, c.difference, PCT_DIFF)
            book.value(ws, r, 5, c.tolerance or None, color=GREY)
            book.value(ws, r, 6, c.result.upper(), color=BLACK)
            ctx.recon_diff.append(None)
        ws.cell(row=r, column=7).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    end = 5 + len(rep.checks)
    ws.conditional_formatting.add(f"A6:F{end}", FormulaRule(formula=['$F6="CHECK"'], fill=SEV_FILL["warning"]))
    ws.conditional_formatting.add(f"F6:F{end}", FormulaRule(formula=['$F6="CLOSE"'], fill=SEV_FILL["info"]))
    ws.cell(row=end + 2, column=1, value=f"Percent checks are in points of gross potential rent. A CHECK is a gap for a human to look at, not an error: rents move and units turn during a year. CLOSE = passes but uses more than {CLOSE_SHARE:.0%} of its tolerance. Tolerances are our adjustable defaults, not industry standards; the Sources tab lists each one and how to change it.").font = _font(GREY, italic=True)
    ws.freeze_panes = "B6"
    _widths(ws, [52, 13, 13, 11, 11, 9, 80])
    _print_setup(ws)


# ---------- quick underwrite ----------

UW_SHEET = "Quick Underwrite"
# (row, label, number format, note). Inputs start blank: nothing here is assumed for you.
UW_INPUTS = [
    (6, "Purchase price", MONEY, "Your number"),
    (7, "Loan amount", MONEY, "Your number"),
    (8, "Interest rate (annual)", '0.00%', "e.g. 6.25%"),
    (9, "Amortization (years)", '0', "Blank or 0 = interest-only"),
    (10, "Management fee (% of total income)", '0.00%', "Blank = keep the T-12 management fee"),
    (11, "Real estate taxes, year 1 ($)", MONEY, "Blank = reassessed from rows 14-15 if both are typed, else the T-12 taxes"),
    (12, "Insurance, year 1 ($)", MONEY, "Blank = keep the T-12 insurance (use your quote)"),
    (13, "Replacement reserves ($ per unit per year)", MONEY, "Blank = none. Taken below NOI, before debt service"),
    (14, "Tax reassessment: assessed value (% of price)", '0.00%', "Your county's ratio. Used only when row 11 is blank"),
    (15, "Tax reassessment: millage (tax $ per $1,000 assessed)", '0.000', "Your county's rate. Price x ratio x millage / 1,000 = column C"),
]
REASSESSED = 'IF(AND(N($B$14)>0,N($B$15)>0,N($B$6)>0),$B$6*$B$14*$B$15/1000,"")'  # Quick Underwrite C15


def _quick_underwrite_tab(book: Book, ctx: Ctx) -> None:
    """Going-in check on the cleaned numbers: the user's price, loan and a few standard adjustments in, cap rate, debt yield
    and DSCR out. Every input starts blank, so nothing is assumed; with blank inputs the NOI equals the T-12's."""
    ws = book.sheet(UW_SHEET, grid=False)
    _title_block(book, ws, ctx, "Quick underwrite (your inputs, our cleaned T-12)", 4)
    ws.cell(row=5, column=1, value="Inputs (yellow cells; blank until you type)").font = _font(NAVY, True)
    for r, label, fmt, note in UW_INPUTS:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    book.formula(ws, 15, 3, REASSESSED, "", MONEY)
    o = f"{q(OS_SHEET)}!"
    T, T3 = ctx.os_t12_col, ctx.os_t3_col
    A = ctx.report.t12.annual  # "T-12", or "T-6 annualized" on a short statement
    row = ctx.os_row
    units = ctx.summary_cell.get("Total units")
    sqft = ctx.summary_cell.get("Total rentable sq ft")

    head = 16
    _header_row(ws, head, ["Underwritten NOI", A, f"T-3 income, {A} expenses", "How"], {1, 4})
    v_inc = (ctx.os_vals["income"][0], ctx.os_vals["income"][1])
    v_exp = ctx.os_vals["expense"][0]
    cat = lambda k: f"{o}${T}${row[k]}" if k in row else "0"  # noqa: E731

    lines = [
        ("Total income", lambda col: f"{o}${T if col == 'B' else T3}${row['income']}", lambda i: v_inc[i], f"{A}, or last 3 months x 4 (Operating Statement)"),
        (f"Operating expenses, {A}", lambda col: f"{o}${T}${row['expense']}", lambda i: v_exp, "Operating Statement"),
        (f"Management fee: swap {A} for your %", lambda col: f'IF($B$10="",0,$B$10*{col}17-{cat("management_fee")})', lambda i: 0.0, f"Your % x total income, less the {A} fee"),
        (f"Real estate taxes: swap {A} for yours", lambda col: f'IF($B$11<>"",$B$11,IF($C$15="",{cat("taxes")},$C$15))-{cat("taxes")}', lambda i: 0.0,
         f"Your year-1 taxes (row 11, else the reassessment in C15), less the {A} taxes"),
        (f"Insurance: swap {A} for yours", lambda col: f'IF($B$12="",0,$B$12-{cat("insurance")})', lambda i: 0.0, f"Your quote, less the {A} insurance"),
        ("Underwritten operating expenses", lambda col: f"SUM({col}18:{col}21)", lambda i: v_exp, ""),
        ("Underwritten NOI", lambda col: f"{col}17-{col}22", lambda i: v_inc[i] - v_exp, "Total income - underwritten expenses"),
        ("Replacement reserves", lambda col: f'IF($B$13="",0,$B$13*{units or 0})', lambda i: 0.0, "Your $ per unit x units" if units else "Needs a rent roll for the unit count"),
        ("Net cash flow before debt service", lambda col: f"{col}23-{col}24", lambda i: v_inc[i] - v_exp, "NOI - reserves"),
    ]
    for i, (label, f, v, how) in enumerate(lines):
        r = head + 1 + i
        bold = label in ("Underwritten NOI", "Net cash flow before debt service", "Total income")
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        for j, col in enumerate(("B", "C")):
            book.formula(ws, r, 2 + j, f(col), v(j), MONEY, bold=bold)
        ws.cell(row=r, column=4, value=how).font = _font(GREY, italic=True)
        if label in ("Underwritten NOI",):
            for c in range(1, 4):
                ws.cell(row=r, column=c).border = NOI_BORDER

    r0 = head + len(lines) + 2  # 27
    _header_row(ws, r0, ["Pricing and debt", A, f"T-3 income, {A} expenses", "How"], {1, 4})
    blank = ""
    out = [
        ("Cap rate on price", lambda c: f'IF(OR($B$6="",$B$6=0),"",{c}23/$B$6)', '0.00%', "Underwritten NOI / price"),
        ("Price per unit", lambda c: f'IF(OR($B$6="",{units or 0}=0),"",$B$6/{units or 0})', MONEY, "Price / units"),
        ("Price per sq ft", lambda c: f'IF(OR($B$6="",{sqft or 0}=0),"",$B$6/{sqft or 0})', MONEY2, "Price / rentable sq ft"),
        ("Loan-to-value", lambda c: 'IF(OR($B$6="",$B$6=0,$B$7=""),"",$B$7/$B$6)', PCT, "Loan / price"),
        ("Debt yield", lambda c: f'IF(OR($B$7="",$B$7=0),"",{c}23/$B$7)', '0.00%', "Underwritten NOI / loan"),
        ("Annual debt service", lambda c: f'IF(OR($B$7="",$B$8=""),"",{q(PF_SHEET)}!$C${DB + 15})', MONEY,
         "Year 1 of the Pro Forma debt schedule: interest-only years, floating rate and amortization all count"),
        ("DSCR (net cash flow / debt service)", lambda c: f'IF(OR(B{r0 + 6}="",B{r0 + 6}=0),"",{c}25/B{r0 + 6})', '0.00"x"', "After reserves, before debt service"),
        ("Cash flow after debt service", lambda c: f'IF(B{r0 + 6}="","",{c}25-B{r0 + 6})', MONEY, "Net cash flow - debt service"),
    ]
    for i, (label, f, fmt, how) in enumerate(out):
        r = r0 + 1 + i
        ws.cell(row=r, column=1, value=label)
        for j, col in enumerate(("B", "C")):
            book.formula(ws, r, 2 + j, f(col), blank, fmt)
        ws.cell(row=r, column=4, value=how).font = _font(GREY, italic=True)
    _debt_sizing_block(book, ws, A)
    short = "" if not ctx.report.t12.partial else (
        f"The statement has {ctx.report.t12.n_months} months, so the {A} column is those months x 12/{ctx.report.t12.n_months}; seasonal lines can make it wrong. ")
    ws.cell(row=r0 + len(out) + 2, column=1, value=(
        f"Nothing on this tab is assumed: with the inputs blank, underwritten NOI is the {A} NOI (or T-3 income with {A} expenses). " + short +
        "This is a first look, not a full model: no growth, no capex budget, no closing costs. Reserves stay below NOI.")).font = _font(GREY, italic=True)
    ws.freeze_panes = "A5"
    _widths(ws, [44, 16, 24, 70])
    _print_setup(ws, landscape=False)


DS_HEAD = 39  # debt sizing block on the Quick Underwrite tab; below everything the Pro Forma tab links to
DS_INPUTS = [
    (40, "Lender max loan-to-value", PCT, "Blank = no LTV limit"),
    (41, "Lender min DSCR", '0.00"x"', "Blank = no DSCR limit. Sized on net cash flow (after reserves), at the rate and amortization above"),
    (42, "Lender min debt yield", '0.00%', "Blank = no debt yield limit. Sized on underwritten NOI"),
]


def _debt_sizing_block(book: Book, ws, A: str) -> None:
    """The biggest loan each lender limit allows, the lowest of them, and which limit binds. Limits start blank, so no
    lender terms are assumed; a limit left blank is skipped, and with all three blank the max loan stays blank."""
    _header_row(ws, DS_HEAD, ["Debt sizing (your lender's limits)", A, f"T-3 income, {A} expenses", "How"], {1, 4})
    for r, label, fmt, note in DS_INPUTS:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    ds = "{c}25/$B$41"  # most debt service the DSCR allows
    out = [
        (43, "Max loan by LTV", 'IF(OR($B$40="",N($B$6)=0),"",$B$40*$B$6)', MONEY, "Max LTV x price"),
        (44, "Max loan by DSCR", 'IF(OR(N($B$41)<=0,N($B$8)<=0),"",IF(N($B$9)=0,' + ds + '/$B$8,PV($B$8/12,$B$9*12,-' + ds + '/12)))', MONEY,
         "Net cash flow / min DSCR = most debt service; the loan that payment carries (interest-only if amortization is blank)"),
        (45, "Max loan by debt yield", 'IF(N($B$42)<=0,"",{c}23/$B$42)', MONEY, "Underwritten NOI / min debt yield"),
        (46, "Max loan (lowest of the limits you set)", 'IF(COUNT({c}43:{c}45)=0,"",MIN({c}43:{c}45))', MONEY, "Limits left blank are skipped"),
        (47, "Binding limit", 'IF({c}46="","",IF({c}46={c}43,"LTV",IF({c}46={c}44,"DSCR","Debt yield")))', "General", "The limit that sets the max loan"),
        (48, "Your loan less the max (+ = over)", 'IF(OR({c}46="",$B$7=""),"",$B$7-{c}46)', MONEY, "Loan on row 7 less the max loan"),
    ]
    for r, label, f, fmt, how in out:
        ws.cell(row=r, column=1, value=label).font = _font(bold=r == 46)
        for j, col in enumerate(("B", "C")):
            book.formula(ws, r, 2 + j, f.replace("{c}", col), "", fmt, bold=r == 46)
        ws.cell(row=r, column=4, value=how).font = _font(GREY, italic=True)


OB_SHEET = "Operating Build"
OB_GPR_IN, OB_RENT_G, OB_OTHER_G, OB_REF = 7, 8, 14, 15
OB_PCT_IN = {"loss_to_lease": 9, "vacancy": 10, "concessions": 11, "bad_debt": 12, "non_revenue_units": 13}
OB_REV = 18  # first revenue row (GPR); the deductions follow in OB_PCT_IN order
OB_NRI, OB_OTHER, OB_UNMAPPED, OB_INCOME, OB_ECON = 24, 25, 26, 27, 28
OB_EXP_HEAD = 30
OB_YEARS = [get_column_letter(3 + i) for i in range(11)]  # years 1-11 (C-M), the same columns as the Pro Forma
OB_PU, OB_HOW = 3 + len(OB_YEARS), 4 + len(OB_YEARS)  # "Year 1 per unit" and "How" columns


def _operating_build_tab(book: Book, ctx: Ctx) -> None:
    """Revenue and expenses line by line for years 1-6, feeding Pro Forma rows 14 and 15. Revenue starts from gross
    potential rent; each loss is a % of GPR (blank = the T-12's own share, carried forward). Each expense line grows at
    its own rate (blank = the Pro Forma expense growth). With every input blank this equals the T-12 grown at the
    Pro Forma rates, so nothing is assumed."""
    ws = book.sheet(OB_SHEET, grid=False)
    _title_block(book, ws, ctx, "Operating build (revenue and expenses line by line, years 1-11)", OB_HOW)
    o, u, p = f"{q(OS_SHEET)}!", f"{q(UW_SHEET)}!", f"{q(PF_SHEET)}!"
    T, A = ctx.os_t12_col, ctx.report.t12.annual
    v = {k: x[0] for k, x in ctx.os_vals.items()}
    os_ref = lambda k: f"{o}${T}${ctx.os_row[k]}" if k in ctx.os_row else "0"  # noqa: E731
    units = ctx.summary_cell.get("Total units")
    n_units = len(ctx.report.rent_roll.units) if ctx.report.rent_roll else 0
    Y = OB_YEARS

    ws.cell(row=5, column=1, value="Inputs (yellow cells; blank until you type). Growth rates are on the Pro Forma tab.").font = _font(NAVY, True)
    _header_row(ws, 6, ["Revenue inputs", ""] + [f"Year {i}" for i in range(1, 11)] + ["Year 11 (exit NOI)", "", "Blank means"], {1, OB_HOW})
    inputs = [
        (OB_GPR_IN, "Gross potential rent, year 1 ($)", MONEY, Y[:1], f"The {A} gross potential rent"),
        (OB_RENT_G, "Market rent growth (GPR growth)", '0.00%', Y[1:], "The Pro Forma income growth (B6)"),
        (OB_PCT_IN["loss_to_lease"], "Loss-to-lease (% of GPR)", '0.00%', Y, f"Last year's %; year 1 = the {A} share. Type losses as positive %"),
        (OB_PCT_IN["vacancy"], "Vacancy (% of GPR)", '0.00%', Y, f"Last year's %; year 1 = the {A} share"),
        (OB_PCT_IN["concessions"], "Concessions (% of GPR)", '0.00%', Y, f"Last year's %; year 1 = the {A} share"),
        (OB_PCT_IN["bad_debt"], "Bad debt (% of GPR)", '0.00%', Y, f"Last year's %; year 1 = the {A} share"),
        (OB_PCT_IN["non_revenue_units"], "Non-revenue units (% of GPR)", '0.00%', Y, f"Last year's %; year 1 = the {A} share"),
        (OB_OTHER_G, "Other income growth", '0.00%', Y[1:], "The Pro Forma income growth (B6)"),
    ]
    for r, label, fmt, cols, note in inputs:
        ws.cell(row=r, column=1, value=label)
        for col in cols:
            c = ws[f"{col}{r}"]
            c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=OB_HOW, value=note).font = _font(GREY, italic=True)
    ws.cell(row=OB_REF, column=1, value="For reference: rent roll market rent x 12").font = _font(GREY, italic=True)
    mkt = ctx.summary_cell.get("Market rent, all units (monthly)")
    if mkt:
        mv = next((m.value for _, m in ctx.report.metrics if m.name == "Market rent, all units (monthly)"), None)
        book.formula(ws, OB_REF, 3, f"{mkt}*12", mv * 12 if isinstance(mv, (int, float)) else "", MONEY)
        ws.cell(row=OB_REF, column=OB_HOW, value="Not used unless you type it (or =C15) in C7. The rent roll's market rents are the manager's numbers").font = _font(GREY, italic=True)
    else:
        ws.cell(row=OB_REF, column=3, value="No rent roll").font = _font(GREY, italic=True)

    per_unit = lambda r: (f'IFERROR(C{r}/{units},"")' if units else None)  # noqa: E731

    def put(r: int, label: str, f: Callable[[int, str], str], val: float, bold: bool = False, how: str = "", fmt: str = MONEY, border=None) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        for i, col in enumerate(Y):
            book.formula(ws, r, 3 + i, f(i, col), val, fmt, bold=bold)
        if fmt == MONEY and (pu := per_unit(r)):
            book.formula(ws, r, OB_PU, pu, val / n_units if n_units else "", MONEY, bold=bold)
        ws.cell(row=r, column=OB_HOW, value=how).font = _font(GREY, italic=True)
        if border is not None:
            for col in range(1, OB_HOW):
                ws.cell(row=r, column=col).border = border

    _header_row(ws, OB_REV - 1, ["Revenue", ""] + [f"Year {i}" for i in range(1, 11)] + ["Year 11 (exit NOI)", "Year 1 per unit", "How"], {1, OB_HOW})
    G = OB_REV
    put(G, "Gross potential rent", lambda i, c: f'IF(C{OB_GPR_IN}="",{os_ref("gpr")},C{OB_GPR_IN})' if i == 0 else
        f'{Y[i - 1]}{G}*(1+IF({c}{OB_RENT_G}="",N({p}$B$6),{c}{OB_RENT_G}))', v.get("gpr", 0.0), how="Year 1 from C7 or the T-12; then grows at row 8")
    for j, (k, ir) in enumerate(OB_PCT_IN.items(), start=1):
        r = G + j
        first = f'IF(C{ir}="",IFERROR({os_ref(k)}/{os_ref("gpr")}*C{G},{os_ref(k)}),-C{ir}*C{G})'
        later = lambda i, c, r=r, ir=ir: f'IF({c}{ir}="",IFERROR({Y[i - 1]}{r}/{Y[i - 1]}{G}*{c}{G},{Y[i - 1]}{r}),-{c}{ir}*{c}{G})'
        put(r, CATEGORY_NAMES[k], lambda i, c, first=first, later=later: first if i == 0 else later(i, c), v.get(k, 0.0),
            how=f"-(% on row {ir}) x GPR")
    put(OB_NRI, "Net rental income", lambda i, c: f"SUM({c}{G}:{c}{G + 5})", sum(v.get(k, 0.0) for k in ["gpr", *OB_PCT_IN]), bold=True,
        border=TOTAL_BORDER)
    put(OB_OTHER, CATEGORY_NAMES["other_income"], lambda i, c: os_ref("other_income") if i == 0 else
        f'{Y[i - 1]}{OB_OTHER}*(1+IF({c}{OB_OTHER_G}="",N({p}$B$6),{c}{OB_OTHER_G}))', v.get("other_income", 0.0), how="Grows at row 14")
    put(OB_UNMAPPED, "Unmapped income (see Flags)", lambda i, c: os_ref("unmapped_income") if i == 0 else
        f"{Y[i - 1]}{OB_UNMAPPED}*(1+N({p}$B$6))", v.get("unmapped_income", 0.0), how="Grows at the Pro Forma income growth")
    put(OB_INCOME, "Total income (before renovation premiums)", lambda i, c: f"{c}{OB_NRI}+{c}{OB_OTHER}+{c}{OB_UNMAPPED}",
        v.get("income", 0.0), bold=True, border=TOTAL_BORDER, how="Pro Forma row 14 adds the renovation premiums")
    gpr0 = v.get("gpr", 0.0)
    put(OB_ECON, "Economic occupancy (net rental income / GPR)", lambda i, c: f'IFERROR({c}{OB_NRI}/{c}{G},"")',
        (sum(v.get(k, 0.0) for k in ["gpr", *OB_PCT_IN]) / gpr0) if gpr0 else "", fmt=PCT)

    _, exp_keys = _os_rows(ctx.report.t12)
    _header_row(ws, OB_EXP_HEAD, ["Operating expenses", "Growth per year"] + [f"Year {i}" for i in range(1, 11)] +
                ["Year 11 (exit NOI)", "Year 1 per unit", "How"], {1, OB_HOW})
    r0 = OB_EXP_HEAD + 1
    for j, k in enumerate(exp_keys):
        r = r0 + j
        c_in = ws.cell(row=r, column=2)
        c_in.fill, c_in.number_format, c_in.font = INPUT_FILL, '0.00%', _font(BLUE)
        grow = lambda i, c, r=r: f'{Y[i - 1]}{r}*(1+IF($B{r}="",N({p}$B$7),$B{r}))'
        if k == "management_fee":
            f = lambda i, c, grow=grow: (f'IF({u}$B$10="",{os_ref(k)},{u}$B$10*{p}{c}14)' if i == 0 else  # noqa: E731
                                         f'IF({u}$B$10="",{grow(i, c)},{u}$B$10*{p}{c}14)')
            how = "Quick Underwrite fee % x Pro Forma income each year; blank % = the T-12 fee, grown"
        elif k in ("taxes", "insurance"):
            adj = 20 if k == "taxes" else 21
            f = lambda i, c, grow=grow, adj=adj, k=k: f"{os_ref(k)}+{u}$B${adj}" if i == 0 else grow(i, c)  # noqa: E731
            how = f"Year 1 = Quick Underwrite ({'row 11 or the reassessment' if k == 'taxes' else 'row 12'}); then grows at column B"
        else:
            f = lambda i, c, grow=grow, k=k: os_ref(k) if i == 0 else grow(i, c)  # noqa: E731
            how = f"Year 1 = {A}; then grows at column B"
        put(r, CATEGORY_NAMES[k], f, v.get(k, 0.0), how=how)
    tot = r0 + len(exp_keys)
    ctx.ob_expense_row = tot
    put(tot, "Total operating expenses", lambda i, c: f"SUM({c}{r0}:{c}{tot - 1})", v.get("expense", 0.0), bold=True, border=TOTAL_BORDER)
    put(tot + 1, "Expense ratio (% of total income)", lambda i, c: f'IFERROR({c}{tot}/{p}{c}14,"")',
        (v.get("expense", 0.0) / v["income"]) if v.get("income") else "", fmt=PCT)
    ws.cell(row=tot + 3, column=1, value=(
        "Blank inputs change nothing: GPR and other income grow at the Pro Forma income growth, each loss keeps its T-12 share of GPR, "
        "and each expense grows at the Pro Forma expense growth. The year after your hold is the buyer's first year, used only for the sale price. "
        "The management fee follows income when a % is set on Quick Underwrite. Reserves and capital spending stay below NOI on the Pro Forma.")
    ).font = _font(GREY, italic=True)
    ws.freeze_panes = "C7"
    _widths(ws, [44, 14] + [14] * 10 + [16, 14, 60])
    _print_setup(ws)


PF_SHEET = "Pro Forma"
MAX_HOLD = 10
PF_YEARS = [get_column_letter(3 + i) for i in range(MAX_HOLD + 1)]  # C..M = years 1-11 (year 11 only as a 10-year hold's exit NOI)
PF_TEN = PF_YEARS[:MAX_HOLD]  # C..L = years 1-10
HOLD = "$C$12"  # the hold period in use (B12, or 5 when blank)
PF_INPUTS = [
    (6, "Income growth per year", '0.00%', "Blank = flat (no growth)"),
    (7, "Expense growth per year", '0.00%', "Blank = flat (no growth)"),
    (8, "Exit cap rate (on the year after the sale)", '0.00%', "Blank = no sale, so no IRR"),
    (9, "Selling costs (% of sale price)", '0.00%', "Blank = none"),
    (10, "Closing costs at purchase ($)", MONEY, "Blank = none"),
    (11, "Capital spending by year ($)", MONEY, "Years 1 to 10 across (B to K). Blank = none. Below NOI"),
    (12, "Hold period (years)", "0", "1 to 10. Blank = 5. C12 shows the hold in use"),
]


def _pro_forma_tab(book: Book, ctx: Ctx) -> None:
    """Ten years from the Quick Underwrite year 1, a sale at the end of the hold (1-10 years, blank = 5), and IRR. Price, loan, rate and amortization
    come from the Quick Underwrite inputs; growth, exit cap and costs are typed here. Nothing is assumed: blank growth is
    flat, and with no price or no exit cap the returns stay blank."""
    ws = book.sheet(PF_SHEET, grid=False)
    _title_block(book, ws, ctx, "Pro forma: 10-year cash flow, sale at the end of your hold (your inputs, our cleaned T-12)", 13)
    ws.cell(row=5, column=1, value="Inputs (yellow cells; blank until you type). Price and loan are on the Quick Underwrite tab.").font = _font(NAVY, True)
    for r, label, fmt, note in PF_INPUTS:
        ws.cell(row=r, column=1, value=label)
        for col in range(2, 2 + MAX_HOLD if r == 11 else 3):
            c = ws.cell(row=r, column=col)
            c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=2 + MAX_HOLD if r == 11 else 4, value=note).font = _font(GREY, italic=True)
    book.formula(ws, 12, 3, f"IF(N($B$12)<1,5,MIN({MAX_HOLD},INT($B$12)))", 5, "0", bold=True)
    u = f"{q(UW_SHEET)}!"
    price, loan, rate, amort = f"{u}$B$6", f"{u}$B$7", f"{u}$B$8", f"{u}$B$9"
    inc0, exp0 = ctx.os_vals["income"][0], ctx.os_vals["expense"][0]
    years = PF_YEARS
    _header_row(ws, 13, ["", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)] + [f"Year {MAX_HOLD + 1} (exit NOI)"], {1})

    def row(r: int, label: str, cells: dict[str, tuple[str, Any]], fmt: str = MONEY, bold: bool = False, border=None) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        for col, (f, v) in cells.items():
            book.formula(ws, r, ord(col) - 64, f, v, fmt, bold=bold)
            if border is not None:
                ws.cell(row=r, column=ord(col) - 64).border = border
        if border is not None:
            ws.cell(row=r, column=1).border = border

    # Income and expenses come line by line from the Operating Build tab (same columns, years 1-6); renovation premiums
    # (row RH+7) are added to income on top, not grown. Blank build inputs = the old lump growth at B6 / B7.
    b = f"{q(OB_SHEET)}!"
    inc = {c: (f"{b}{c}{OB_INCOME}+{c}{RH + 7}", inc0) for c in years}
    exp = {c: (f"{b}{c}{ctx.ob_expense_row}", exp0) for c in years}
    row(14, "Total income", inc)
    row(15, "Operating expenses", exp)
    row(16, "Net operating income", {c: (f"{c}14-{c}15", inc0 - exp0) for c in years}, bold=True, border=NOI_BORDER)
    five = PF_TEN  # cash flow years 1-10
    row(17, "Replacement reserves", {c: (f"N({u}$B$24)", 0.0) for c in five})
    row(18, "Capital spending (incl. renovations)", {c: (f"N({chr(ord('B') + i)}11)+{c}{RH + 6}", 0.0) for i, c in enumerate(five)})
    row(19, "Cash flow before debt service", {c: (f"{c}16-{c}17-{c}18", inc0 - exp0) for c in five}, bold=True)
    row(20, "Debt service", {c: (f"{c}{DB + 15}", 0.0) for c in five})
    row(21, "Cash flow after debt service", {c: (f"{c}19-{c}20", inc0 - exp0) for c in five}, bold=True)

    ws.cell(row=23, column=1, value="Sale at the end of the hold (C12)").font = _font(NAVY, True)
    exit_noi = f"INDEX($D$16:${years[-1]}$16,{HOLD})"  # NOI of the year after the sale (the buyer's first year)
    row(24, "Sale price (next year's NOI / exit cap)", {"B": (f'IF(N($B$8)=0,"",{exit_noi}/$B$8)', "")})
    row(25, "Selling costs", {"B": ('IF(B24="","",-B24*N($B$9))', "")})
    row(26, "Loan payoff", {"B": (f'IF(B24="","",-INDEX($C${DB + 18}:${PF_TEN[-1]}${DB + 18},{HOLD}))', "")})
    row(27, "Net sale proceeds", {"B": ('IF(B24="","",B24+B25+B26)', "")}, bold=True)

    ws.cell(row=29, column=1, value="Returns").font = _font(NAVY, True)
    # Year 0: unlevered = price, closing costs and cash spent at closing; levered = the equity from sources and uses.
    unlev = {"B": (f'IF(N({price})=0,"",-({price}*(1+N($B${SU + 5}))+N($B$10)+N($B${SU + 3})+{SET_ASIDE}+N($B${SU + 4})))', "")}
    # A loan with no interest rate would be free money: debt service reads 0 and levered returns balloon. So levered
    # returns stay blank until the rate is typed, and when the loan covers the whole cost (no equity, so no IRR).
    no_rate = f"MIN($C${DB + 13}:INDEX($C${DB + 13}:${PF_TEN[-1]}${DB + 13},{HOLD}))<=0"  # a year in the hold with no rate
    no_lev = f'OR(N({price})=0,AND(N({loan})>0,{no_rate}),N($B${SU + 17})<=0)'
    lev = {"B": (f'IF({no_lev},"",-$B${SU + 17})', "")}
    for i, c in enumerate(five):
        y = i + 1  # after the sale year every flow is 0
        unlev[c] = (f'IF({y}>{HOLD},0,{c}19+{c}{CP_SET}+IF({y}={HOLD},IF($B$24="",0,$B$24+$B$25),0))', inc0 - exp0 if y <= 5 else 0.0)
        lev[c] = (f"IF({y}>{HOLD},0,{c}21+{c}{CP_SET}+{c}{DB + 22}+IF({y}={HOLD},N($B$27),0))", inc0 - exp0 if y <= 5 else 0.0)  # + net refinance proceeds
    row(30, "Unlevered cash flows", unlev)
    row(31, "Levered cash flows", lev)
    outs = [
        (32, "Unlevered IRR", 'IF(OR(B30="",B24=""),"",IFERROR(IRR(B30:L30),""))', PCT, "Price + closing costs in; cash flow before debt service and the sale, net of selling costs, out"),
        (33, "Levered IRR", 'IF(OR(B31="",B24=""),"",IFERROR(IRR(B31:L31),""))', PCT, "Equity in; cash flow after debt service and net sale proceeds out"),
        (34, "Equity multiple", 'IF(OR(B31="",B24="",N(B31)>=0),"",(SUM(C31:L31)+' + CALLED + ')/(-B31+' + CALLED + '))', '0.00"x"', "Everything paid out / all equity put in (at closing, plus any put in later for capital spending)"),
        (35, "Cash-on-cash, year 1", 'IF(OR(B31="",N(B31)>=0),"",C' + str(CP_OUT) + '/(-B31+C' + str(CP_EQ) + '))', PCT, "Year-1 cash paid out after debt service / equity put in by then"),
    ]
    for r, label, f, fmt, how in outs:
        ws.cell(row=r, column=1, value=label).font = _font(bold=True)
        book.formula(ws, r, 2, f, "", fmt, bold=True)
        ws.cell(row=r, column=3, value=how).font = _font(GREY, italic=True)
    why = (f'IF(AND(N({loan})>0,{no_rate}),"Levered returns are blank: type the interest rate on Quick Underwrite (row 8).",'
           f'IF(AND(N({price})>0,N($B${SU + 17})<=0),"Levered returns are blank: the loan covers the whole cost, so there is no equity.",""))')
    book.formula(ws, 29, 2, why, "", "General").font = _font("B91C1C", True)
    _rehab_block(book, ws, ctx, row, years)
    _exit_cap_sensitivity(book, ws)
    _downside_case(book, ws, inc0, exp0)
    _sources_uses(book, ws, ctx)
    _debt_schedule(book, ws)
    _breakeven(book, ws, ctx)
    _waterfall(book, ws)
    _price_cap_grid(book, ws)
    _capital_funding(book, ws, inc0 - exp0)
    ws.cell(row=37, column=1, value=(
        "Income and expenses are built line by line on the Operating Build tab: year 1 is the T-12 with your Quick Underwrite tax, insurance and "
        "management changes, and each line grows by the rates above unless you set its own there. "
        "Reserves come from the Quick Underwrite tab; debt service from the debt schedule below. The sale is at the end of the hold in C12 and "
        "uses the next year's NOI (the buyer's first year); cash flows after the sale are 0. "
        "No assumption is made for you: blank growth means flat, and returns stay blank until there's a price and an exit cap.")).font = _font(GREY, italic=True)
    ws.freeze_panes = "B14"
    _widths(ws, [40] + [15] * 11 + [17, 15])
    _print_setup(ws)


def _reno_cached(ctx: Ctx) -> Any:
    """The weighted renovation premium as written on the Unit Mix tab (its cached value), "" when there is none."""
    ws_cache = ctx.reno_cache if hasattr(ctx, "reno_cache") else None
    return ws_cache if ws_cache is not None else ""


RH = 39  # value-add renovation block on the Pro Forma tab, below the returns
RH_INPUTS = [
    (RH + 1, "Units renovated per year", "0", "Years 1 to 10 across (B to K). Blank = none"),
    (RH + 2, "Cost per unit renovated ($)", MONEY, "Blank = none. Counted as capital spending, below NOI"),
    (RH + 3, "Rent premium per renovated unit ($ per month)", MONEY, "Blank = none. Added to income, not grown"),
    (RH + 4, "Months of premium in the year a unit is done", "0", "Blank = 0 (premium starts the next year). 12 = the whole year"),
]


def _rehab_block(book: Book, ws, ctx: Ctx, row, years: list[str]) -> None:
    """Value-add renovations: units per year, cost per unit and rent premium in; cumulative units, renovation cost and
    added rent per year out, feeding income (row 14) and capital spending (row 18). Blank inputs add nothing. No
    downtime or vacancy during the renovation is modeled; the note says so."""
    ws.cell(row=RH, column=1, value="Value-add renovations (yellow cells; blank until you type)").font = _font(NAVY, True)
    for r, label, fmt, note in RH_INPUTS:
        ws.cell(row=r, column=1, value=label)
        for col in range(2, 2 + MAX_HOLD if r == RH + 1 else 3):
            c = ws.cell(row=r, column=col)
            c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=2 + MAX_HOLD if r == RH + 1 else 4, value=note).font = _font(GREY, italic=True)
    units = ctx.summary_cell.get("Total units")
    did = lambda i: f"N({get_column_letter(2 + i)}{RH + 1})" if i < MAX_HOLD else "0"  # noqa: E731  units done in year i+1 (none in year 11)
    cum, cost, add = {}, {}, {}
    for i, c in enumerate(years):
        prev = f"{years[i - 1]}{RH + 5}" if i else "0"
        cum[c] = (f"{prev}+{did(i)}", 0.0)
        if i < MAX_HOLD:
            cost[c] = (f"{did(i)}*N($B${RH + 2})", 0.0)
        add[c] = (f"N($B${RH + 3})*({prev}*12+{did(i)}*MIN(12,N($B${RH + 4})))", 0.0)
    for r, label, cells, fmt in ((RH + 5, "Units renovated to date", cum, "#,##0"), (RH + 6, "Renovation cost", cost, MONEY),
                                 (RH + 7, "Added rent from renovations", add, MONEY)):
        ws.cell(row=r, column=1, value=label)
        for col, (f, v) in cells.items():
            book.formula(ws, r, ord(col) - 64, f, v, fmt)
    if ctx.reno_cell:
        book.formula(ws, RH + 3, 3, f'IF({ctx.reno_cell}="","",{ctx.reno_cell})', _reno_cached(ctx), MONEY, color=GREEN)
        ws.cell(row=RH + 3, column=4, value="Blank = none. Added to income, not grown. C = the premium renovated units already get on the rent roll (Unit Mix), for reference only; type your own in B").font = _font(GREY, italic=True)
    ws.cell(row=RH + 8, column=1, value="Check: renovated units vs the rent roll")
    if units:
        book.formula(ws, RH + 8, 2, f'IF({PF_TEN[-1]}{RH + 5}>{units},"More units renovated than the rent roll has","OK")', "OK", "General")
    else:
        ws.cell(row=RH + 8, column=2, value="No rent roll, so no unit count to check against").font = _font(GREY, italic=True)
    ws.cell(row=RH + 9, column=1, value=(
        "Renovation cost is in capital spending (row 18), below NOI. Added rent is in total income (row 14) and is not grown. "
        "Downtime and vacancy while a unit is being renovated are not modeled; cut the months of premium in the renovation year to allow for them.")
    ).font = _font(GREY, italic=True)


SN = 50  # exit cap sensitivity block on the Pro Forma tab, below the renovations
SN_STEPS = (-2, -1, 0, 1, 2)


def _exit_cap_sensitivity(book: Book, ws) -> None:
    """Levered IRR and equity multiple at your exit cap and at steps above and below it. The step is typed; blank = no
    table, so no spread is assumed. Each row re-prices only the year-5 sale; every other cash flow is row 31's."""
    ws.cell(row=SN, column=1, value="Exit cap sensitivity (levered)").font = _font(NAVY, True)
    ws.cell(row=SN + 1, column=1, value="Step between exit caps")
    c = ws.cell(row=SN + 1, column=2)
    c.fill, c.number_format, c.font = INPUT_FILL, '0.00%', _font(BLUE)
    ws.cell(row=SN + 1, column=4, value="Blank = no table. A step of 0.25% shows your exit cap -0.50% to +0.50%").font = _font(GREY, italic=True)
    _header_row(ws, SN + 2, ["Exit cap", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)] + ["Levered IRR", "Equity multiple"], set())
    for i, k in enumerate(SN_STEPS):
        r = SN + 3 + i
        cap = f"$B$8+{k}*$B${SN + 1}" if k else "$B$8"
        book.formula(ws, r, 1, f'IF(OR(N($B${SN + 1})<=0,N($B$8)=0,$B$31="",{cap}<=0),"",{cap})', "", '0.00%', bold=k == 0)
        book.formula(ws, r, 2, f'IF($A{r}="","",B$31)', "", MONEY)
        ex = f"INDEX($D$16:${PF_YEARS[-1]}$16,{HOLD})"
        for i, col in enumerate(PF_TEN):  # the sale year re-prices the sale at this row's cap; every other flow is row 31's
            book.formula(ws, r, 3 + i, f'IF($A{r}="","",{col}$31+IF({i + 1}={HOLD},({ex}/$A{r}-{ex}/$B$8)*(1-N($B$9)),0))', "", MONEY)
        book.formula(ws, r, 3 + MAX_HOLD, f'IF($A{r}="","",IFERROR(IRR(B{r}:{PF_TEN[-1]}{r}),""))', "", PCT, bold=k == 0)
        book.formula(ws, r, 4 + MAX_HOLD, f'IF(OR($A{r}="",N(B{r})>=0),"",(SUM(C{r}:{PF_TEN[-1]}{r})+{CALLED})/(-B{r}+{CALLED}))', "", '0.00"x"', bold=k == 0)
    ws.cell(row=SN + 3 + len(SN_STEPS), column=1, value=(
        "The middle row is your exit cap and matches the levered IRR above. Only the sale price changes from row to row; "
        "cash flow, selling costs and the loan payoff are the same.")).font = _font(GREY, italic=True)
    ws.column_dimensions[get_column_letter(4 + MAX_HOLD)].width = 15


DN = 60  # downside case block on the Pro Forma tab, below the exit cap sensitivity
DN_INPUTS = [
    (DN + 1, "Extra income loss (% of total income, every year)", '0.00%', "Vacancy, bad debt or concessions on top of the base case. Blank = none"),
    (DN + 2, "Change to income growth per year", '0.00%', "e.g. -1.00% turns 3% growth into 2%. Blank = same as the base case"),
    (DN + 3, "Change to expense growth per year", '0.00%', "e.g. +1.00%. Blank = same as the base case"),
    (DN + 4, "Change to exit cap rate", '0.00%', "e.g. +0.50%. Blank = same as the base case"),
]


def _downside_case(book: Book, ws, inc0: float, exp0: float) -> None:
    """The five years rerun with the user's shocks: extra income loss, slower income growth, faster expense growth and a
    wider exit cap. Reserves, capital spending (renovations included), renovation premiums and debt service are the base
    case's. With every shock blank the downside equals the base case, so nothing is assumed."""
    ws.cell(row=DN, column=1, value="Downside case (yellow cells; blank = same as the base case)").font = _font(NAVY, True)
    for r, label, fmt, note in DN_INPUTS:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    H = DN + 5
    _header_row(ws, H, ["", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)] + [f"Year {MAX_HOLD + 1} (exit NOI)"], {1})
    years = PF_YEARS
    five = PF_TEN
    R = {k: H + 1 + i for i, k in enumerate(("gross", "loss", "inc", "exp", "noi", "cf", "dscr", "flow"))}
    cap = f"($B$8+N($B${DN + 4}))"

    def put(key: str, label: str, cells: dict[str, tuple[str, Any]], fmt: str = MONEY, bold: bool = False) -> None:
        ws.cell(row=R[key], column=1, value=label).font = _font(bold=bold)
        for col, (f, v) in cells.items():
            book.formula(ws, R[key], ord(col) - 64, f, v, fmt, bold=bold)

    # Each year moves by the base case's own year-on-year change (renovation premium aside) plus the shock. With uniform
    # growth that change is 1 + B6, so this is the same as growing at B6 + shock.
    ratio = lambda c, p, r, extra: f"IFERROR(({c}{r}{extra.format(c=c)})/({p}{r}{extra.format(c=p)}),1+N($B${6 if r == 14 else 7}))"  # noqa: E731
    put("gross", "Income before the extra loss", {c: ("C14" if i == 0 else
        f"({years[i - 1]}{R['gross']}-{years[i - 1]}{RH + 7})*({ratio(c, years[i - 1], 14, '-{c}' + str(RH + 7))}+N($B${DN + 2}))+{c}{RH + 7}", inc0)
        for i, c in enumerate(years)})
    put("loss", "Extra income loss", {c: (f"-{c}{R['gross']}*N($B${DN + 1})", 0.0) for c in years})
    put("inc", "Total income", {c: (f"{c}{R['gross']}+{c}{R['loss']}", inc0) for c in years})
    put("exp", "Operating expenses", {c: ("C15" if i == 0 else f"{years[i - 1]}{R['exp']}*({ratio(c, years[i - 1], 15, '')}+N($B${DN + 3}))", exp0)
                                       for i, c in enumerate(years)})
    put("noi", "Net operating income", {c: (f"{c}{R['inc']}-{c}{R['exp']}", inc0 - exp0) for c in years}, bold=True)
    put("cf", "Cash flow after debt service (and any refinance)", {c: (f"{c}{R['noi']}-{c}17-{c}18+{c}{CP_SET}-{c}20+{c}{DB + 22}", inc0 - exp0) for c in five})
    put("dscr", "DSCR (after reserves)", {c: (f'IF(OR({i + 1}>{HOLD},N({c}20)=0),"",({c}{R["noi"]}-{c}17)/{c}20)', "")
                                          for i, c in enumerate(five)}, '0.00"x"')
    sale = f'IF(OR(N($B$8)=0,{cap}<=0),0,INDEX($D${R["noi"]}:${years[-1]}${R["noi"]},{HOLD})/{cap}*(1-N($B$9))+N($B$26))'
    flows = {"B": ("B31", "")}
    flows.update({c: (f"IF({i + 1}>{HOLD},0,{c}{R['cf']}+IF({i + 1}={HOLD},{sale},0))", inc0 - exp0 if i < 5 else 0.0)
                  for i, c in enumerate(five)})
    put("flow", "Levered cash flows", flows)
    o = R["flow"] + 2
    ok = f'OR(B31="",N($B$8)=0,{cap}<=0)'
    outs = [
        ("Levered IRR", f'IF({ok},"",IFERROR(IRR(B{R["flow"]}:L{R["flow"]}),""))', "B33", PCT),
        ("Equity multiple", f'IF(OR({ok},N(B31)>=0),"",(SUM(C{R["flow"]}:L{R["flow"]})+{CALLED})/(-B31+{CALLED}))', "B34", '0.00"x"'),
        ("Lowest DSCR during the hold", f'IF(COUNT(C{R["dscr"]}:L{R["dscr"]})=0,"",MIN(C{R["dscr"]}:L{R["dscr"]}))', "", '0.00"x"'),
    ]
    _header_row(ws, o, ["", "Downside", "Base case"], {1})
    for i, (label, f, base, fmt) in enumerate(outs):
        r = o + 1 + i
        ws.cell(row=r, column=1, value=label).font = _font(bold=True)
        book.formula(ws, r, 2, f, "", fmt, bold=True)
        if base:
            book.formula(ws, r, 3, f'IF({base}="","",{base})', "", fmt)
    ws.cell(row=o + 1 + len(outs) + 1, column=1, value=(
        "Base case DSCR is on the Quick Underwrite tab (year 1). Reserves, capital spending, renovation premiums and debt service "
        "are the same as the base case; only the shocks above change.")).font = _font(GREY, italic=True)


SU = 83  # sources and uses block on the Pro Forma tab, below the downside case
SU_INPUTS = [
    (SU + 1, "Loan fees (% of loan)", '0.00%', "Origination and lender fees. Blank = none. Financing cost: in equity, not in the unlevered return"),
    (SU + 2, "Other financing costs ($)", MONEY, "Rate cap, lender legal, and so on. Blank = none"),
    (SU + 3, "Capital spending funded at closing ($)", MONEY, "On top of the yearly plan. Blank = none. Don't also put it in row 11 or the renovation block. To set aside part of the plan, use the capital spending block at the bottom"),
    (SU + 4, "Reserves and working capital funded at closing ($)", MONEY, "Blank = none. Treated as spent, not added back at the sale"),
    (SU + 5, "Closing costs (% of price)", '0.00%', "On top of the $ in row 10. Blank = none"),
]


def _sources_uses(book: Book, ws, ctx: Ctx) -> None:
    """Every dollar needed at closing and where it comes from. Equity is the plug (total uses less the loan) and is the
    year-0 levered cash flow. Blank inputs add nothing, so with only a price and loan this matches the old equity."""
    ws.cell(row=SU, column=1, value="Sources and uses at closing (yellow cells; blank = none)").font = _font(NAVY, True)
    for r, label, fmt, note in SU_INPUTS:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    u = f"{q(UW_SHEET)}!"
    price, loan = f"{u}$B$6", f"{u}$B$7"
    units = ctx.summary_cell.get("Total units")
    has = f"N({price})=0"
    _header_row(ws, SU + 6, ["Uses", "$", "% of total", "Per unit"], {1})
    uses = [
        ("Purchase price", f"N({price})"),
        ("Closing costs", f"N($B$10)+N($B${SU + 5})*N({price})"),
        ("Loan fees", f"N($B${SU + 1})*N({loan})"),
        ("Other financing costs", f"N($B${SU + 2})"),
        ("Capital spending funded at closing", f"N($B${SU + 3})+{SET_ASIDE}"),
        ("Reserves and working capital", f"N($B${SU + 4})"),
    ]
    tot = SU + 7 + len(uses)  # SU + 13

    def line(r: int, label: str, f: str, bold: bool = False) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        book.formula(ws, r, 2, f'IF({has},"",{f})', "", MONEY, bold=bold)
        book.formula(ws, r, 3, f'IF(OR(B{r}="",N($B${tot})=0),"",B{r}/$B${tot})', "", PCT, bold=bold)
        if units:
            book.formula(ws, r, 4, f'IF(B{r}="","",B{r}/{units})', "", MONEY, bold=bold)
        if bold:
            for col in range(1, 5):
                ws.cell(row=r, column=col).border = TOTAL_BORDER

    for i, (label, f) in enumerate(uses):
        line(SU + 7 + i, label, f)
    line(tot, "Total uses", f"SUM(B{SU + 7}:B{tot - 1})", bold=True)
    _header_row(ws, SU + 15, ["Sources", "$", "% of total", "Per unit"], {1})
    line(SU + 16, "Loan", f"N({loan})")
    line(SU + 17, "Equity required", f"B{tot}-B{SU + 16}")
    line(SU + 18, "Total sources", f"B{SU + 16}+B{SU + 17}", bold=True)
    ws.cell(row=SU + 20, column=1, value=(
        "Equity is what's left after the loan, and it is the year-0 levered cash flow (row 31). The unlevered return (row 30) "
        "pays the price, closing costs and cash spent at closing, but not loan fees or financing costs.")).font = _font(GREY, italic=True)


DB = 106  # debt schedule on the Pro Forma tab, below sources and uses
DB_INPUTS = [
    (DB + 1, "Interest-only years", "0", "Blank = none (fully interest-only if amortization on Quick Underwrite is blank)"),
    (DB + 2, "Floating rate: spread over the index", '0.00%', "Blank = fixed at the Quick Underwrite rate"),
    (DB + 3, "Floating rate: index by year", '0.00%', "Years 1 to 10 across (C to L). Your forecast; used only with a spread"),
    (DB + 4, "Rate cap strike (highest index you pay)", '0.00%', "Blank = no cap. The cap's cost goes in sources and uses"),
    (DB + 5, "Refinance at the end of year", "0", "Before the sale year (C12). Blank = no refinance"),
    (DB + 6, "Refinance loan amount ($)", MONEY, "The new loan. Pays off the old one; the rest goes to equity"),
    (DB + 7, "Refinance interest rate", '0.00%', "Fixed"),
    (DB + 8, "Refinance amortization (years)", "0", "Blank = interest-only"),
    (DB + 9, "Refinance costs (% of new loan)", '0.00%', "Blank = none"),
]


def _debt_schedule(book: Book, ws) -> None:
    """Year-by-year loan: rate (fixed, or index capped plus spread), interest-only years then amortizing on the remaining
    term, an optional refinance at the end of a year, and the balance paid off at the sale. Debt service is computed as
    12 monthly payments, so with the new inputs blank it equals the old fixed-rate loan exactly."""
    ws.cell(row=DB, column=1, value="Debt schedule (yellow cells; blank = the Quick Underwrite loan as typed)").font = _font(NAVY, True)
    for r, label, fmt, note in DB_INPUTS:
        ws.cell(row=r, column=1, value=label)
        for col in PF_TEN if r == DB + 3 else ("B",):
            c = ws[f"{col}{r}"]
            c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=3 + MAX_HOLD if r == DB + 3 else 4, value=note).font = _font(GREY, italic=True)
    u = f"{q(UW_SHEET)}!"
    loan, rate, amort = f"N({u}$B$7)", f"N({u}$B$8)", f"N({u}$B$9)"
    io, sp, cap, ry = f"N($B${DB + 1})", f"$B${DB + 2}", f"$B${DB + 4}", f"N($B${DB + 5})"
    ramt, rrate, ram, rcost = f"N($B${DB + 6})", f"N($B${DB + 7})", f"N($B${DB + 8})", f"N($B${DB + 9})"
    refi_ok = f"AND({ry}>=1,{ry}<{HOLD},{ramt}>0)"
    five = PF_TEN
    _header_row(ws, DB + 11, ["", ""] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)], {1})
    rows = {"year": DB + 12, "rate": DB + 13, "begin": DB + 14, "ds": DB + 15, "int": DB + 16, "prin": DB + 17, "end": DB + 18,
            "payoff": DB + 19, "new": DB + 20, "cost": DB + 21, "net": DB + 22}
    R = rows

    def put(key: str, label: str, f, val, fmt: str = MONEY, bold: bool = False) -> None:
        ws.cell(row=R[key], column=1, value=label).font = _font(bold=bold)
        for i, c in enumerate(five):
            book.formula(ws, R[key], 3 + i, f(i, c), val, fmt, bold=bold)

    for i, c in enumerate(five):
        book.value(ws, R["year"], 3 + i, i + 1, "0", color=BLACK)
    ws.cell(row=R["year"], column=1, value="Year")
    after = lambda c: f"AND({refi_ok},{c}{R['year']}>{ry})"  # noqa: E731  this year is on the refinance loan
    put("rate", "Interest rate", lambda i, c: (
        f'IF({after(c)},{rrate},IF(AND({sp}<>"",{c}{DB + 3}<>""),IF({cap}="",{c}{DB + 3},MIN({c}{DB + 3},{cap}))+{sp},{rate}))'), 0.0, '0.00%')
    put("begin", "Beginning balance", lambda i, c: f"{loan}" if i == 0 else
        f"IF(AND({refi_ok},{five[i - 1]}{R['year']}={ry}),{ramt},{five[i - 1]}{R['end']})", 0.0)
    # Amortizing months already paid before this year: original loan after its IO years; refinance loan since it began.
    orig = (f"IF(OR({amort}=0,{c_}{R['year']}<={io}),{c_}{R['begin']}*{c_}{R['rate']},"
            f"-PMT({c_}{R['rate']}/12,{amort}*12-12*MAX(0,{c_}{R['year']}-1-{io}),{c_}{R['begin']})*12)") if (c_ := "{c}") else ""
    new = (f"IF({ram}=0,{c_}{R['begin']}*{c_}{R['rate']},"
           f"-PMT({c_}{R['rate']}/12,{ram}*12-12*({c_}{R['year']}-1-{ry}),{c_}{R['begin']})*12)")
    put("ds", "Debt service", lambda i, c: f"IF({c}{R['begin']}=0,0,IF({after(c)},{new.format(c=c)},{orig.format(c=c)}))", 0.0, bold=True)
    put("end", "Ending balance", lambda i, c: (
        f"IF({c}{R['begin']}=0,0,IF({c}{R['rate']}=0,{c}{R['begin']}-{c}{R['ds']},FV({c}{R['rate']}/12,12,{c}{R['ds']}/12,-{c}{R['begin']})))"), 0.0)
    put("prin", "Principal paid", lambda i, c: f"{c}{R['begin']}-{c}{R['end']}", 0.0)
    put("int", "Interest paid", lambda i, c: f"{c}{R['ds']}-{c}{R['prin']}", 0.0)
    put("payoff", "Refinance: old loan paid off", lambda i, c: f"IF(AND({refi_ok},{c}{R['year']}={ry}),-{c}{R['end']},0)", 0.0)
    put("new", "Refinance: new loan", lambda i, c: f"IF(AND({refi_ok},{c}{R['year']}={ry}),{ramt},0)", 0.0)
    put("cost", "Refinance: costs", lambda i, c: f"-{c}{R['new']}*{rcost}", 0.0)
    put("net", "Net refinance proceeds to equity", lambda i, c: f"SUM({c}{R['payoff']}:{c}{R['cost']})", 0.0, bold=True)
    ws.cell(row=R["net"] + 2, column=1, value=(
        "Debt service is 12 monthly payments. The amortization schedule starts when the interest-only years end. "
        "A floating rate is your index forecast, capped at the strike, plus the spread. Net refinance proceeds go to equity in "
        "the refinance year (row 31); a negative number means cash in to close the refinance. The ending balance in the sale "
        "year is paid off at the sale (B26).")).font = _font(GREY, italic=True)


BE = DB + 25  # breakeven occupancy on the Pro Forma tab, below the debt schedule


def _breakeven(book: Book, ws, ctx: Ctx) -> None:
    """Breakeven occupancy each year: the share of potential income needed to pay operating expenses and debt service.
    Potential income = gross potential rent + other income (Operating Build, plus any renovation premium). Reserves and
    capital spending are left out, as the note says."""
    b = f"{q(OB_SHEET)}!"
    ws.cell(row=BE, column=1, value="Breakeven occupancy").font = _font(NAVY, True)
    _header_row(ws, BE + 1, ["", ""] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)], {1})
    five = PF_TEN
    pot = lambda c: f"({b}{c}{OB_REV}+{b}{c}{OB_OTHER}+{b}{c}{OB_UNMAPPED}+{c}{RH + 7})"  # noqa: E731
    v = {k: x[0] for k, x in ctx.os_vals.items()}
    p0 = v.get("gpr", 0.0) + v.get("other_income", 0.0) + v.get("unmapped_income", 0.0)
    e0 = v.get("expense", 0.0)
    lines = [
        ("Potential income (GPR + other income)", lambda c: pot(c), MONEY, p0),
        ("Operating expenses + debt service", lambda c: f"{c}15+{c}20", MONEY, e0),
        ("Breakeven occupancy", lambda c: f'IFERROR(({c}15+{c}20)/{pot(c)},"")', PCT, e0 / p0 if p0 else ""),
    ]
    for j, (label, f, fmt, val) in enumerate(lines):
        r = BE + 2 + j
        ws.cell(row=r, column=1, value=label).font = _font(bold=j == 2)
        for i, c in enumerate(five):
            book.formula(ws, r, 3 + i, f(c), val, fmt, bold=j == 2)
    ws.cell(row=BE + 6, column=1, value=(
        "Breakeven occupancy = (operating expenses + debt service) / (gross potential rent + other income). The share of potential "
        "income the property must collect to cover both. Reserves and capital spending are not in it. Compare with the economic "
        "occupancy on the Operating Build tab.")).font = _font(GREY, italic=True)


WF = BE + 9  # GP/LP waterfall on the Pro Forma tab, below breakeven occupancy
WF_INPUTS = [
    (WF + 1, "LP share of equity", '0.00%', "e.g. 90%. Blank = no waterfall. GP puts in the rest, on the same terms"),
    (WF + 2, "Preferred return (per year)", '0.00%', "Compounded yearly on LP capital. Blank = 0% (capital back first, then the promote)"),
    (WF + 3, "GP promote above the preferred return", '0.00%', "Share of cash off the top to the GP once the LP has its pref. Blank = 0%"),
    (WF + 4, "Second hurdle: LP IRR", '0.00%', "Blank = one tier only (the promote above stays all the way up)"),
    (WF + 5, "GP promote above the second hurdle", '0.00%', "Blank = 0%"),
]
WF_ROWS = ["flow", "call", "dist", "h1beg", "t1", "lp1", "rest", "h2beg", "t2", "lp2", "t3", "lp3", "lp", "gp", "h1end", "h2end", "lpcf", "gpcf"]
WF_OUT = WF + 7 + len(WF_ROWS) + 2  # header of the waterfall returns; LP IRR is the next row
WF_LABELS = {
    "flow": "Levered cash flow (row 31)", "call": "Capital called", "dist": "Cash to distribute",
    "h1beg": "LP pref balance before this year's cash", "t1": "Tier 1: capital back + pref (split by equity share)",
    "lp1": "  LP from tier 1", "rest": "Cash above the pref", "h2beg": "LP second-hurdle balance before this year's cash",
    "t2": "Tier 2: up to the second hurdle", "lp2": "  LP from tier 2", "t3": "Tier 3: above the second hurdle", "lp3": "  LP from tier 3",
    "lp": "LP distributions", "gp": "GP distributions (co-invest + promote)", "h1end": "LP pref balance after", "h2end": "LP second-hurdle balance after",
    "lpcf": "LP cash flows", "gpcf": "GP cash flows",
}


def _waterfall(book: Book, ws) -> None:
    """GP/LP distribution waterfall on the levered cash flows (row 31). Equity is split by the LP share; tier 1 returns
    capital plus a compounding preferred return pari passu; above it the GP takes a promote off the top and the rest is
    split by equity share; an optional second LP-IRR hurdle steps the promote up. Hurdle balances grow at their rate and
    every LP distribution reduces them; negative years are capital calls, split by equity share. Blank LP share = off."""
    ws.cell(row=WF, column=1, value="GP / LP waterfall (yellow cells; blank LP share = no waterfall)").font = _font(NAVY, True)
    for r, label, fmt, note in WF_INPUTS:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    on = f"$C${WF + 1}"
    book.formula(ws, WF + 1, 3, f'AND(N($B${WF + 1})>0,N($B${WF + 1})<=1,N($B$31)<0)', False, "General")
    sh, pref, p1, h2, p2 = (f"N($B${WF + 1})", f"N($B${WF + 2})", f"N($B${WF + 3})", f"$B${WF + 4}", f"N($B${WF + 5})")
    head = WF + 7
    _header_row(ws, head, ["", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)], {1})
    R = {k: head + 1 + i for i, k in enumerate(WF_ROWS)}
    cols = ["B"] + PF_TEN
    F: dict[str, Callable[[str, str], str]] = {
        "flow": lambda c, p: f"{c}31",
        "call": lambda c, p: f"{c}{CP_EQ}+MAX(0,-({c}{R['flow']}+{c}{CP_EQ}))",
        "dist": lambda c, p: f"MAX(0,{c}{R['flow']}+{c}{CP_EQ})",
        "h1beg": lambda c, p: f"{p}{R['h1end']}*(1+{pref})+{c}{R['call']}*{sh}",
        "t1": lambda c, p: f"MIN({c}{R['dist']},{c}{R['h1beg']}/{sh})",
        "lp1": lambda c, p: f"{c}{R['t1']}*{sh}",
        "rest": lambda c, p: f"{c}{R['dist']}-{c}{R['t1']}",
        "h2beg": lambda c, p: f'IF({h2}="",0,{p}{R["h2end"]}*(1+N({h2}))+{c}{R["call"]}*{sh})',
        "t2": lambda c, p: (f'IF({h2}="",{c}{R["rest"]},MIN({c}{R["rest"]},IFERROR(MAX(0,{c}{R["h2beg"]}-{c}{R["lp1"]})/((1-{p1})*{sh}),{c}{R["rest"]})))'),
        "lp2": lambda c, p: f"{c}{R['t2']}*(1-{p1})*{sh}",
        "t3": lambda c, p: f"{c}{R['rest']}-{c}{R['t2']}",
        "lp3": lambda c, p: f"{c}{R['t3']}*(1-{p2})*{sh}",
        "lp": lambda c, p: f"{c}{R['lp1']}+{c}{R['lp2']}+{c}{R['lp3']}",
        "gp": lambda c, p: f"{c}{R['dist']}-{c}{R['lp']}",
        "h1end": lambda c, p: f"MAX(0,{c}{R['h1beg']}-{c}{R['lp']})",
        "h2end": lambda c, p: f'IF({h2}="",0,MAX(0,{c}{R["h2beg"]}-{c}{R["lp"]}))',
        "lpcf": lambda c, p: f"{c}{R['lp']}-{c}{R['call']}*{sh}",
        "gpcf": lambda c, p: f"{c}{R['gp']}-{c}{R['call']}*(1-{sh})",
    }
    year0 = {"h1end": f"-B31*{sh}", "h2end": f'IF({h2}="",0,-B31*{sh})', "lpcf": f"B31*{sh}", "gpcf": f"B31*(1-{sh})", "flow": "B31"}
    for k in WF_ROWS:
        r = R[k]
        bold = k in ("lp", "gp", "lpcf", "gpcf")
        ws.cell(row=r, column=1, value=WF_LABELS[k]).font = _font(bold=bold)
        if k in year0:
            book.formula(ws, r, 2, f'IF(NOT({on}),"",{year0[k]})', "", MONEY, bold=bold)
        for i, c in enumerate(PF_TEN):
            book.formula(ws, r, 3 + i, f'IF(NOT({on}),"",{F[k](c, cols[i])})', "", MONEY, bold=bold)
    L = PF_TEN[-1]
    o = WF_OUT
    outs = [
        ("LP IRR", f'IF(OR(NOT({on}),$B$24=""),"",IFERROR(IRR(B{R["lpcf"]}:{L}{R["lpcf"]}),""))', PCT),
        ("LP equity multiple", f'IF(OR(NOT({on}),$B$24=""),"",(SUM(C{R["lpcf"]}:{L}{R["lpcf"]})+{CALLED}*{sh})/(-B{R["lpcf"]}+{CALLED}*{sh}))', '0.00"x"'),
        ("GP IRR", f'IF(OR(NOT({on}),$B$24="",N($B${WF + 1})>=1),"",IFERROR(IRR(B{R["gpcf"]}:{L}{R["gpcf"]}),""))', PCT),
        ("GP equity multiple", f'IF(OR(NOT({on}),$B$24="",N($B${WF + 1})>=1),"",(SUM(C{R["gpcf"]}:{L}{R["gpcf"]})+{CALLED}*(1-{sh}))/(-B{R["gpcf"]}+{CALLED}*(1-{sh})))', '0.00"x"'),
        ("GP promote earned", f'IF(NOT({on}),"",SUM(C{R["gp"]}:{L}{R["gp"]})-(1-{sh})*SUM(C{R["dist"]}:{L}{R["dist"]}))', MONEY),
        ("Check: LP + GP = levered cash flows", f'IF(NOT({on}),"",IF(ABS(SUM(B{R["lpcf"]}:{L}{R["lpcf"]})+SUM(B{R["gpcf"]}:{L}{R["gpcf"]})-SUM(B31:{L}31))<1,"OK","DOES NOT TIE"))', "General"),
    ]
    _header_row(ws, o, ["Waterfall returns", ""], {1})
    for i, (label, f, fmt) in enumerate(outs):
        r = o + 1 + i
        ws.cell(row=r, column=1, value=label).font = _font(bold=True)
        book.formula(ws, r, 2, f, "", fmt, bold=True)
    ws.cell(row=o + len(outs) + 2, column=1, value=(
        "Tier 1 pays capital back plus the preferred return, split by equity share. Above it the GP takes its promote off the top "
        "and the rest is split by equity share; with a second hurdle, the higher promote starts once the LP's IRR reaches it. "
        "Hurdles compound yearly on the cash flows here (yearly, not monthly). Promote earned = GP cash beyond its equity share.")
    ).font = _font(GREY, italic=True)


GR = WF_OUT + 11  # two-way sensitivity grid (price x exit cap) on the Pro Forma tab, below the waterfall
GR_IRR = GR + 4  # first row of the levered IRR grid (5 prices down, 5 exit caps across in B-F)
GR_EM = GR + 11  # first row of the equity multiple grid
GR_FLOW = GR + 19  # first of the 25 cash-flow rows behind the grids
CP = GR_FLOW + 27  # how capital spending is funded, on the Pro Forma tab below the grid
CP_INPUTS = [
    (CP + 1, "Set aside at closing (% of the capital plan)", '0.00%', "Raised at closing and spent as the work is done. 100% = all of it. Blank = none"),
    (CP + 2, "Of the rest, paid with new equity (%)", '0.00%', "Put in by the partners the year it's spent. 100% = all of it. Blank = paid from the property's cash flow"),
]
CP_PLAN, CP_SET, CP_EQ, CP_CASH, CP_LEFT, CP_OUT = (CP + 5 + i for i in range(6))
SET_ASIDE = f"SUM($C${CP_SET}:${PF_TEN[-1]}${CP_SET})"  # raised at closing for later spending
CALLED = f"SUM($C${CP_EQ}:${PF_TEN[-1]}${CP_EQ})"  # equity put in after closing for capital spending


def _capital_funding(book: Book, ws, noi0: float) -> None:
    """Who pays for capital spending (row 18), and when: money raised at closing, new equity in the year it's spent, or
    the property's cash flow. Blank = cash flow, as before. New equity is in and out in the same year, so it leaves the
    yearly cash flows and IRR alone; it raises the equity the multiple and cash-on-cash are measured on."""
    ws.cell(row=CP, column=1, value="Capital spending: when it's funded and who pays (yellow cells; blank = the property's cash flow)").font = _font(NAVY, True)
    for r, label, fmt, note in CP_INPUTS:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    _header_row(ws, CP + 4, ["", ""] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)], {1})
    up, eq = f"N($B${CP + 1})", f"N($B${CP + 2})"
    rows = [
        (CP_PLAN, "Capital spending during the hold (row 18)", lambda i, c: f"IF({i + 1}>{HOLD},0,{c}18)"),
        (CP_SET, "  From money set aside at closing", lambda i, c: f"{c}{CP_PLAN}*{up}"),
        (CP_EQ, "  From new equity that year", lambda i, c: f"{c}{CP_PLAN}*(1-{up})*{eq}"),
        (CP_CASH, "  From the property's cash flow", lambda i, c: f"{c}{CP_PLAN}-{c}{CP_SET}-{c}{CP_EQ}"),
        (CP_LEFT, "Set aside and not yet spent, end of year", lambda i, c: f"{SET_ASIDE}-SUM($C{CP_SET}:{c}{CP_SET})"),
        (CP_OUT, "Cash paid out after debt service (negative = cash flow falls short)", lambda i, c: f"IF({i + 1}>{HOLD},0,{c}21+{c}{CP_SET}+{c}{CP_EQ})"),
    ]
    for r, label, f in rows:
        ws.cell(row=r, column=1, value=label).font = _font(bold=r == CP_OUT)
        for i, c in enumerate(PF_TEN):
            book.formula(ws, r, 3 + i, f(i, c), noi0 if r == CP_OUT and i < 5 else 0.0, MONEY, bold=r == CP_OUT)
    ws.cell(row=CP_OUT + 2, column=1, value=(
        "Money set aside at closing is in sources and uses and earns no interest until it's spent, so it lowers the IRR. Paying with new equity instead of "
        "cash flow doesn't change the IRR: the same dollars go in and come out in the same year. It does change the equity multiple and cash-on-cash. "
        "The Monthly Cash Flow tab shows the months when cash flow alone isn't enough.")).font = _font(GREY, italic=True)


def _price_cap_grid(book: Book, ws) -> None:
    """Levered IRR and equity multiple at five prices (down) and five exit caps (across), each a step from your inputs.
    Steps are typed; blank = no grid, so no spread is assumed. Each cell is its own row of cash flows below: year 0 moves
    by the price change (the loan and closing costs stay as typed), the sale year re-prices the sale at that exit cap,
    every other flow is row 31's. The middle cell is your levered IRR."""
    u = f"{q(UW_SHEET)}!"
    ws.cell(row=GR, column=1, value="Sensitivity: price x exit cap (levered)").font = _font(NAVY, True)
    for r, label, fmt, note in ((GR + 1, "Price step ($)", MONEY, "Blank = no grid. $250,000 shows your price -$500,000 to +$500,000"),
                                (GR + 2, "Exit cap step", '0.00%', "Blank = no grid. 0.25% shows your exit cap -0.50% to +0.50%")):
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2)
        c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)
    ps, cs = f"$B${GR + 1}", f"$B${GR + 2}"
    on = f'AND(N({ps})>0,N({cs})>0,N($B$8)>0,N({u}$B$6)>0,$B$31<>"",$B$33<>"")'
    caps = [f"$B$8+{k}*{cs}" if k else "$B$8" for k in SN_STEPS]
    prices = [f"{u}$B$6+{k}*{ps}" if k else f"{u}$B$6" for k in SN_STEPS]
    ex = f"INDEX($D$16:${PF_YEARS[-1]}$16,{HOLD})"
    L = PF_TEN[-1]
    for top, title in ((GR_IRR, "Levered IRR"), (GR_EM, "Equity multiple")):
        _header_row(ws, top - 1, [f"{title}: price (down) x exit cap (across)", "", "", "", "", ""], {1})
        for j, cap in enumerate(caps):
            book.formula(ws, top - 1, 2 + j, f'IF(OR(NOT({on}),{cap}<=0),"",{cap})', "", '0.00%', bold=True)
    for i, pr in enumerate(prices):
        for top in (GR_IRR, GR_EM):
            book.formula(ws, top + i, 1, f'IF(OR(NOT({on}),{pr}<=0),"",{pr})', "", MONEY, bold=True)
    _header_row(ws, GR_FLOW - 1, ["Cash flows behind the grid (price, exit cap)", "Year 0"] + [f"Year {n}" for n in range(1, MAX_HOLD + 1)]
                + ["Levered IRR", "Equity multiple"], {1})
    for i, k in enumerate(SN_STEPS):
        for j, kc in enumerate(SN_STEPS):
            r = GR_FLOW + 5 * i + j
            hp, hc = f"$A${GR_IRR + i}", f"{get_column_letter(2 + j)}${GR_IRR - 1}"
            ws.cell(row=r, column=1, value=f"Price {k:+d} step(s), exit cap {kc:+d} step(s)" if k or kc else "Your price and exit cap")
            book.formula(ws, r, 2, f'IF(OR({hp}="",{hc}=""),"",$B$31-({hp}-{u}$B$6)*(1+N($B${SU + 5})))', "", MONEY)
            for n, col in enumerate(PF_TEN):
                book.formula(ws, r, 3 + n, f'IF($B{r}="","",{col}$31+IF({n + 1}={HOLD},({ex}/{hc}-{ex}/$B$8)*(1-N($B$9)),0))', "", MONEY)
            book.formula(ws, r, 3 + MAX_HOLD, f'IF($B{r}="","",IFERROR(IRR(B{r}:{L}{r}),""))', "", PCT)
            book.formula(ws, r, 4 + MAX_HOLD, f'IF(OR($B{r}="",N($B{r})>=0),"",(SUM(C{r}:{L}{r})+{CALLED})/(-B{r}+{CALLED}))', "", '0.00"x"')
            m, n_ = get_column_letter(3 + MAX_HOLD), get_column_letter(4 + MAX_HOLD)
            book.formula(ws, GR_IRR + i, 2 + j, f'IF($B{r}="","",{m}{r})', "", PCT, bold=k == 0 and kc == 0)
            book.formula(ws, GR_EM + i, 2 + j, f'IF($B{r}="","",{n_}{r})', "", '0.00"x"', bold=k == 0 and kc == 0)
    ws.cell(row=GR_EM + 6, column=1, value=(
        "The middle cell is your price and exit cap and matches the levered IRR above. A higher price is paid with more equity: the loan, "
        "dollar closing costs, NOI and taxes stay as typed; closing costs typed as a % move with the price (taxes reassessed on the price, Quick Underwrite rows 14-15, are not re-run here).")
    ).font = _font(GREY, italic=True)


def _on(tab: str, total: str) -> str:
    """SUM($C$5:$L$5) pointed at another tab."""
    return total.replace("SUM(", f"SUM({tab}")


VAL_SHEET = "Deal Summary"
MC_SHEET = "Monthly Cash Flow"  # oyu/monthly_tab.py
VAL_TARGET = 6  # target cap rate input row


def _deal_summary_tab(book: Book, ctx: Ctx) -> None:
    """One page: what the files say, pricing, value at the user's target cap, debt, base and downside returns. Every
    number is a link to the tab that works it out; this tab computes only value at the target cap. Blank inputs on
    those tabs leave the matching lines blank."""
    ws = book.sheet(VAL_SHEET, grid=False)
    _title_block(book, ws, ctx, "Deal summary (one page; links to the other tabs)", 3)
    ws.cell(row=5, column=1, value="Input (yellow cell; blank until you type)").font = _font(NAVY, True)
    ws.cell(row=VAL_TARGET, column=1, value="Your target cap rate")
    c = ws.cell(row=VAL_TARGET, column=2)
    c.fill, c.number_format, c.font = INPUT_FILL, '0.00%', _font(BLUE)
    ws.cell(row=VAL_TARGET, column=3, value="Blank = no value line. Price, loan and returns are typed on Quick Underwrite and Pro Forma").font = _font(GREY, italic=True)
    A = ctx.report.t12.annual
    u, p, mc = f"{q(UW_SHEET)}!", f"{q(PF_SHEET)}!", f"{q(MC_SHEET)}!"
    sm = ctx.summary_cell
    units = sm.get("Total units")
    link = lambda ref: f'IF({ref}="","",{ref})'  # noqa: E731  blank stays blank, not 0
    sections: list[tuple[str, list[tuple[str, str | None, str, str]]]] = [
        ("From your files", [
            ("Units", sm.get("Total units"), "#,##0", "Summary (rent roll)"),
            ("Physical occupancy", sm.get("Physical occupancy"), PCT, "Summary (rent roll)"),
            ("Average in-place rent (occupied)", sm.get("Average in-place rent (occupied)"), MONEY, "Summary (rent roll)"),
            (f"NOI ({A})", sm.get(f"NOI ({A})"), MONEY, "Summary (T-12)"),
            ("Underwritten NOI", f"{u}$B$23", MONEY, f"Quick Underwrite, {A} column, after your tax, insurance and fee changes"),
            ("Flags", "'Summary'!$B$8", "General", "Review the Flags tab before relying on these numbers"),
        ]),
        ("Pricing and value", [
            ("Price", f"{u}$B$6", MONEY, "Quick Underwrite input"),
            ("Price per unit", f"{u}$B$29", MONEY, "Quick Underwrite"),
            (f"Going-in cap rate ({A})", f"{u}$B$28", '0.00%', "Underwritten NOI / price"),
            ("Going-in cap rate (T-3 income)", f"{u}$C$28", '0.00%', f"T-3 income, {A} expenses"),
            ("Value at your target cap rate", None, MONEY, "Underwritten NOI / target cap rate"),
            ("Value per unit at your target cap", None, MONEY, "Value / units"),
            ("Price less value (+ = paying more)", None, MONEY, "Price - value at your target cap"),
        ]),
        ("Debt", [
            ("Loan", f"{u}$B$7", MONEY, "Quick Underwrite input"),
            ("Loan-to-value", f"{u}$B$31", PCT, "Quick Underwrite"),
            ("Debt yield", f"{u}$B$32", '0.00%', "Quick Underwrite"),
            ("DSCR, year 1", f"{u}$B$34", '0.00"x"', "Quick Underwrite, after reserves"),
            ("Max loan from your lender's limits", f"{u}$B$46", MONEY, "Quick Underwrite debt sizing"),
            ("Binding limit", f"{u}$B$47", "General", "Quick Underwrite debt sizing"),
            ("Breakeven occupancy, year 1", f"{p}$C${BE + 4}", PCT, "Pro Forma: (operating expenses + debt service) / (GPR + other income)"),
            ("Interest-only years", f"{p}$B${DB + 1}", "0", "Pro Forma debt schedule input"),
            ("Refinance at the end of year", f"{p}$B${DB + 5}", "0", "Pro Forma debt schedule input"),
            ("Net refinance proceeds", f'IF(N({p}$B${DB + 5})=0,"",SUM({p}$C${DB + 22}:$L${DB + 22}))', MONEY, "Pro Forma debt schedule"),
        ]),
        ("Sources and uses", [
            ("Total uses", f"{p}$B${SU + 13}", MONEY, "Pro Forma sources and uses: price, closing and financing costs, cash spent at closing"),
            ("Equity required", f"{p}$B${SU + 17}", MONEY, "Pro Forma sources and uses: total uses less the loan"),
            ("Equity % of total uses", f"{p}$C${SU + 17}", PCT, "Pro Forma sources and uses"),
        ]),
        ("Returns, base case", [
            ("Hold period (years)", f"{p}$C$12", "0", "Pro Forma B12 (blank = 5)"),
            ("Unlevered IRR", f"{p}$B$32", PCT, "Pro Forma"),
            ("Levered IRR", f"{p}$B$33", PCT, "Pro Forma"),
            ("Equity multiple", f"{p}$B$34", '0.00"x"', "Pro Forma"),
            ("Cash-on-cash, year 1", f"{p}$B$35", PCT, "Pro Forma"),
            ("Exit cap rate", f"{p}$B$8", '0.00%', "Pro Forma input"),
            ("Sale price at exit", f"{p}$B$24", MONEY, "Pro Forma: the year after the sale's NOI / exit cap"),
        ]),
        ("GP / LP waterfall", [
            ("LP IRR", f"{p}$B${WF_OUT + 1}", PCT, "Pro Forma waterfall (blank until you type an LP share)"),
            ("LP equity multiple", f"{p}$B${WF_OUT + 2}", '0.00"x"', "Pro Forma waterfall"),
            ("GP IRR", f"{p}$B${WF_OUT + 3}", PCT, "Pro Forma waterfall"),
            ("GP promote earned", f"{p}$B${WF_OUT + 5}", MONEY, "Pro Forma waterfall: GP cash beyond its equity share"),
        ]),
        ("Returns, downside case", [
            ("Levered IRR", f"{p}$B${DN + 16}", PCT, "Pro Forma downside case"),
            ("Equity multiple", f"{p}$B${DN + 17}", '0.00"x"', "Pro Forma downside case"),
            ("Lowest DSCR during the hold", f"{p}$B${DN + 18}", '0.00"x"', "Pro Forma downside case"),
        ]),
        ("Value-add", [
            ("Proven renovation premium (rent roll, $/month)", ctx.reno_cell or None, MONEY, "Unit Mix: renovated vs classic, occupied units, same bedroom count"),
            ("Renovation premium you underwrote ($/month)", f"{p}$B${RH + 3}", MONEY, "Pro Forma renovation block input"),
        ]),
        ("Monthly view and capital funding", [
            ("Monthly levered IRR", f"{mc}$B$7", PCT, "Monthly Cash Flow tab: the same deal, with cash counted in the month it moves"),
            ("Monthly unlevered IRR", f"{mc}$B$8", PCT, "Monthly Cash Flow tab"),
            ("Capital spending set aside at closing", _on(p, SET_ASIDE), MONEY, "Pro Forma, capital spending block"),
            ("Capital spending paid with new equity later", _on(p, CALLED), MONEY, "Pro Forma, capital spending block"),
            ("Months cash flow falls short", f"{mc}$B$12", "0", "Monthly Cash Flow tab: cash flow doesn't cover debt service and the capital spending it pays for"),
        ]),
    ]
    mv = {m.name: m.value for _, m in ctx.report.metrics}
    errs, warns = len(ctx.report.errors), sum(f.severity == "warning" for f in ctx.report.flags)
    cached = {k: mv.get(k) for k in ("Units", "Physical occupancy", "Average in-place rent (occupied)", f"NOI ({A})")}
    cached["Units"] = mv.get("Total units")
    cached["Underwritten NOI"] = ctx.os_vals["income"][0] - ctx.os_vals["expense"][0]
    cached["Proven renovation premium (rent roll, $/month)"] = _reno_cached(ctx)
    cached["Flags"] = f"{errs} error(s), {warns} warning(s)"
    cached["Hold period (years)"] = 5
    cached |= {k: 0.0 for k in ("Capital spending set aside at closing", "Capital spending paid with new equity later", "Months cash flow falls short")}
    _p0 = sum(ctx.os_vals.get(k, (0.0, 0.0))[0] for k in ("gpr", "other_income", "unmapped_income"))
    cached["Breakeven occupancy, year 1"] = ctx.os_vals["expense"][0] / _p0 if _p0 else ""
    cached = {k: ("" if v is None else v) for k, v in cached.items()}
    r = 8
    rows: dict[str, int] = {}
    for title, lines in sections:
        _header_row(ws, r, [title, "", "Where it comes from"], {1, 3})
        r += 1
        for label, ref, fmt, how in lines:
            ws.cell(row=r, column=1, value=label)
            rows[label] = r
            if ref is not None:
                book.formula(ws, r, 2, link(ref), cached.get(label, ""), fmt, color=GREEN)
            ws.cell(row=r, column=3, value=how).font = _font(GREY, italic=True)
            r += 1
        r += 1
    v, vu, d = rows["Value at your target cap rate"], rows["Value per unit at your target cap"], rows["Price less value (+ = paying more)"]
    t = f"$B${VAL_TARGET}"
    book.formula(ws, v, 2, f'IF(N({t})<=0,"",{u}$B$23/{t})', "", MONEY)
    book.formula(ws, vu, 2, f'IF(OR(B{v}="",N({units or 0})=0),"",B{v}/{units or 0})', "", MONEY)
    book.formula(ws, d, 2, f'IF(OR(B{v}="",N({u}$B$6)=0),"",{u}$B$6-B{v})', "", MONEY)
    for label in ("Units", "Physical occupancy", "Average in-place rent (occupied)", f"NOI ({A})", "Proven renovation premium (rent roll, $/month)"):
        if ws.cell(row=rows[label], column=2).value is None:
            ws.cell(row=rows[label], column=2, value="Not in these files").font = _font(GREY, italic=True)
    ws.cell(row=r, column=1, value=(
        "Green = link to another tab; black = worked out here. Blank = not typed yet on Quick Underwrite or Pro Forma. "
        "Nothing on this page is assumed.")).font = _font(GREY, italic=True)
    ws.freeze_panes = "A4"
    _widths(ws, [40, 22, 70])  # 22 fits "0 error(s), 1 warning(s)"
    _print_setup(ws, landscape=False)


# ---------- summary ----------

def _summary_tab(book: Book, ctx: Ctx, ws) -> None:
    rep = ctx.report
    name, where = _property(rep)
    book.formula(ws, 1, 1, 'B5&""', name or "").font = _font(NAVY, True, 16)
    ws.cell(row=2, column=1, value="Underwriting summary").font = _font(NAVY, True, 12)
    ws.cell(row=3, column=1, value=f"Built by Own Your Underwriting v{__version__} on {date.today().isoformat()}. "
            "Every number is a formula back to the data tabs, or traced on the Sources tab.").font = _font(GREY, italic=True)
    for col in range(1, 5):
        ws.cell(row=3, column=col).border = Border(bottom=Side(style="medium", color=NAVY))
    _error_banner(ws, rep)

    def info(r: int, label: str, v: Any, note: str, fmt: str | None = None, color: str = BLUE) -> None:
        ws.cell(row=r, column=1, value=label).font = _font(bold=True)
        book.value(ws, r, 2, v, fmt, color)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=4, value=note).font = _font(GREY, italic=True)

    info(5, "Property", name, where)
    ws["B5"].fill = INPUT_FILL
    rr = rep.rent_roll
    if rr and rr.as_of:
        info(6, "Rent roll as of", rr.as_of, rr.as_of_source[:1].upper() + rr.as_of_source[1:])
    else:
        info(6, "Rent roll as of", None, "No rent roll uploaded")
    info(7, "T-12 period", _period(rep) or None, f"Month columns in the T-12 header, {rep.t12.header_ref}" if rep.t12 else "No T-12 uploaded")
    errs, warns = len(rep.errors), sum(f.severity == "warning" for f in rep.flags)
    info(8, "Flags", f"{errs} error(s), {warns} warning(s)", "Review the Flags tab before relying on these numbers", color=BLACK)
    if errs:
        ws["B8"].font = _font("B91C1C", True)
    ws.cell(row=9, column=1, value="Blue = read from your files or typed in.  Black = formula.  Green = link to another tab.  Yellow cell = fill in if blank.").font = _font(GREY, size=9)
    ws.merge_cells("A9:D9")

    # Lay out the metric rows first, so formulas can point at each other.
    header = 11
    r = header + 1
    last_sec = None
    pos: dict[int, int] = {}
    for i, (sec, m) in enumerate(rep.metrics):
        if sec != last_sec:
            r += 1
            last_sec = sec
        pos[i] = r
        ctx.summary_cell[m.name] = f"'Summary'!$C${r}"
        ctx.summary_local[m.name] = f"$C${r}"
        r += 1
    ctx._summary_pos = pos  # type: ignore[attr-defined]
    ctx._summary_ws = ws  # type: ignore[attr-defined]


def _fill_summary_metrics(book: Book, ctx: Ctx) -> None:
    rep = ctx.report
    ws = ctx._summary_ws  # type: ignore[attr-defined]
    pos = ctx._summary_pos  # type: ignore[attr-defined]
    header = 11
    _header_row(ws, header, ["Section", "Metric", "Value", "How it is computed"], {1, 2, 4})
    ws.cell(row=header, column=4).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    formulas = {**_rr_formulas(ctx), **_t12_formulas(ctx)}
    cross = ctx.recon_diff
    ci = 0
    last_sec = None
    for i, (sec, m) in enumerate(rep.metrics):
        r = pos[i]
        if sec != last_sec:
            c = ws.cell(row=r - 1, column=1, value=sec)
            c.font, c.fill = _font(NAVY, True), SECTION_FILL
            for col in range(2, 5):
                ws.cell(row=r - 1, column=col).fill = SECTION_FILL
            last_sec = sec
        ws.cell(row=r, column=2, value=m.name)
        fmt = _fmt_for(m.name)
        f = formulas.get(m.name)
        if sec == "Cross-check":
            f = cross[ci] if ci < len(cross) else None
            ci += 1
            fmt = PCT_DIFF
        bold = m.name in ("NOI (T-12)", "NOI (T-3 annualized)", "Total units", "Physical occupancy") or (rep.t12 is not None and m.name == f"NOI ({rep.t12.annual})")
        if f:
            book.formula(ws, r, 3, f, m.value if m.value is not None else "", fmt, bold=bold)
        else:
            book.value(ws, r, 3, m.value, fmt, bold=bold)
        ws.cell(row=r, column=2).font = _font(bold=bold)
        c = ws.cell(row=r, column=4, value=m.basis)
        c.font, c.alignment = _font(GREY), Alignment(indent=1)
    ws.freeze_panes = f"A{header + 1}"
    _widths(ws, [16, 62, 16, 90])
    _print_setup(ws)


def _fmt_for(name: str) -> str:
    n = name.lower()
    if "%" in n or "occupancy" in n or "ratio" in n or " vs " in n:
        return PCT
    if "units" in n and "per unit" not in n or "sq ft" in n:
        return COUNT
    return MONEY


# ---------- flags, sources, model link ----------

def _flags_tab(book: Book, ctx: Ctx) -> None:
    ws = book.sheet("Flags")
    _header_row(ws, 1, ["Severity", "File", "What to check", "Cell"])
    for r, f in enumerate(ctx.report.flags, start=2):
        for c, v in enumerate([f.severity, {"rent_roll": "Rent roll", "om": "Offering memo", "docs": "Quotes and bills", "ar": "A/R aging", "market": "Market data"}.get(f.source, "T-12"), f.message, f.ref], start=1):
            cell = book.value(ws, r, c, v, color=BLACK)
            cell.fill = SEV_FILL.get(f.severity, PatternFill())
            cell.alignment = Alignment(wrap_text=c == 3, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:D{max(len(ctx.report.flags) + 1, 2)}"
    _widths(ws, [10, 10, 100, 24])


def _sources_tab(book: Book, ctx: Ctx) -> None:
    ws = book.sheet("Sources")
    _header_row(ws, 1, ["Section", "Metric", "How it was computed and from which cells", "In this workbook"])
    for r, (sec, m) in enumerate(ctx.report.metrics, start=2):
        book.value(ws, r, 1, sec, color=BLACK)
        book.value(ws, r, 2, m.name, color=BLACK)
        book.value(ws, r, 3, m.basis, color=BLACK)
        book.value(ws, r, 4, ctx.summary_cell.get(m.name, "").replace("$", ""), color=GREY)
    if ctx.report.inputs:
        r = len(ctx.report.metrics) + 3
        c = ws.cell(row=r, column=1, value="Input files")
        c.font, c.fill = _font(NAVY, True), SECTION_FILL
        ws.cell(row=r, column=3, value="SHA-256 fingerprint: run the same file again and it matches; change one cell and it doesn't. The files themselves are not kept.").font = _font(GREY, italic=True)
        for i, (role, name, digest, size) in enumerate(ctx.report.inputs, start=1):
            book.value(ws, r + i, 1, role, color=BLACK)
            book.value(ws, r + i, 2, name, color=BLACK)
            book.value(ws, r + i, 3, digest, color=GREY)
            book.value(ws, r + i, 4, f"{size:,} bytes", color=GREY)
    r = len(ctx.report.metrics) + 3 + (len(ctx.report.inputs) + 2 if ctx.report.inputs else 0)
    c = ws.cell(row=r, column=1, value="Warning thresholds")
    c.font, c.fill = _font(NAVY, True), SECTION_FILL
    ws.cell(row=r, column=3, value="What decides when a flag shows. \"source\" = a published lender rule, cited. \"default\" = our starting point, not an "
            "industry standard: change it with a thresholds file (oyu --export-thresholds, then --thresholds). Thresholds never change a number.").font = _font(GREY, italic=True)
    for i, (t, v, changed) in enumerate(ctx.report.thresholds.rows(), start=1):
        book.value(ws, r + i, 1, t.basis + (" (yours)" if changed else ""), color=BLACK)
        book.value(ws, r + i, 2, f"{t.key} = {fmt_value(t, v)}", color=BLACK)
        book.value(ws, r + i, 3, f"{t.what} {t.why}", color=GREY)
    ws.freeze_panes = "A2"
    _widths(ws, [14, 48, 100, 18])


# Category keys on the Model Link tab, frozen so rows never move. A new category goes at the END of the tab
# (after the T-3 rows), never into this tuple's middle, or templates built on the old rows would break.
LINK_CATEGORIES = ("gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units", "other_income", "unmapped_income",
                   "payroll", "repairs", "turnover", "contract_services", "utilities", "marketing", "general_admin", "management_fee",
                   "taxes", "insurance", "unmapped_expense", "below_line")


# (key, description, where the value comes from) -- fixed order: same row on every deal.
def _link_rows(ctx: Ctx) -> list[tuple[str, str, Callable[[], tuple[str | None, Any, str | None]]]]:
    rep = ctx.report
    metric = {m.name: m.value for _, m in rep.metrics}

    def summary(name: str, fmt: str):
        def get():
            ref = ctx.summary_cell.get(name)
            return (ref, metric.get(name), fmt) if ref else (None, None, fmt)
        return get

    def os(key: str, col_attr: str, full_year_only: bool = False):
        def get():
            if key not in ctx.os_row or (full_year_only and rep.t12.partial):
                return None, None, MONEY  # a short statement has no T-12: those keys stay blank, the annualized_* keys carry it
            t12, t3 = ctx.os_vals[key]
            return f"{q(OS_SHEET)}!${getattr(ctx, col_attr)}${ctx.os_row[key]}", t12 if col_attr == "os_t12_col" else t3, MONEY
        return get

    rows = [
        ("property_name", "Property name", lambda: ("'Summary'!$B$5&\"\"", _property(rep)[0] or "", None)),
        ("rent_roll_as_of", "Rent roll as-of date", lambda: ("IF('Summary'!$B$6=\"\",\"\",'Summary'!$B$6)", rep.rent_roll.as_of if rep.rent_roll and rep.rent_roll.as_of else "", DATE)),
        ("t12_first_month", "First month of the T-12", lambda: (None, rep.t12.month_labels[0] if rep.t12 else None, None)),
        ("t12_last_month", "Last month of the T-12", lambda: (None, rep.t12.month_labels[-1] if rep.t12 else None, None)),
    ]
    for key, name, fmt in (
        ("units", "Total units", COUNT), ("occupied_units", "Occupied units", COUNT), ("vacant_units", "Vacant units", COUNT),
        ("non_revenue_units", "Non-revenue units (model/down)", COUNT), ("physical_occupancy", "Physical occupancy", PCT),
        ("total_sqft", "Total rentable sq ft", COUNT), ("avg_sqft", "Average unit size (sq ft)", COUNT),
        ("market_rent_monthly", "Market rent, all units (monthly)", MONEY), ("market_rent_annual", "Market rent, all units (annual GPR)", MONEY),
        ("avg_market_rent", "Average market rent", MONEY), ("in_place_rent_monthly", "In-place rent, occupied units (monthly)", MONEY),
        ("avg_in_place_rent", "Average in-place rent (occupied)", MONEY), ("loss_to_lease_monthly", "Loss-to-lease (monthly)", MONEY),
        ("loss_to_lease_pct", "Loss-to-lease %", PCT), ("economic_occupancy", "Economic occupancy (rent roll)", PCT),
        ("subsidized_units", "Subsidized / affordable units", COUNT),
    ):
        rows.append((key, name, summary(name, fmt)))
    for k in LINK_CATEGORIES:
        rows.append((f"t12_{k}", f"{CATEGORY_NAMES[k]}, T-12", os(k, "os_t12_col", True)))
    rows += [
        ("t12_total_income", "Total income, T-12", os("income", "os_t12_col", True)),
        ("t12_total_opex", "Total operating expenses, T-12", os("expense", "os_t12_col", True)),
        ("t12_noi", "NOI, T-12", os("noi", "os_t12_col", True)),
        ("expense_ratio", "Expense ratio (T-12)", summary("Expense ratio (T-12)", PCT)),
        ("noi_per_unit", "NOI per unit (T-12)", summary("NOI per unit (T-12)", MONEY)),
        ("opex_per_unit", "Operating expenses per unit (T-12)", summary("Operating expenses per unit (T-12)", MONEY)),
    ]
    for k in LINK_CATEGORIES[:-1]:  # no T-3 for below-NOI items
        rows.append((f"t3a_{k}", f"{CATEGORY_NAMES[k]}, T-3 annualized", os(k, "os_t3_col")))
    rows += [
        ("t3a_total_income", "Total income, T-3 annualized", os("income", "os_t3_col")),
        ("t3a_total_opex", "Total operating expenses, T-3 annualized", os("expense", "os_t3_col")),
        ("t3a_noi", "NOI, T-3 annualized", os("noi", "os_t3_col")),
    ]
    # Added Dec 2026 (expert panel audit). New rows go here, at the end, so older templates keep pointing at the right rows.
    rows += [
        ("t12_net_rental_income", "Net rental income, T-12", os("net_rental_income", "os_t12_col", True)),
        ("t3a_net_rental_income", "Net rental income, T-3 annualized", os("net_rental_income", "os_t3_col")),
    ]
    from .rentroll import RECENT
    for key, name, fmt in (
        ("leased_pct", "Leased %", PCT), ("exposure_pct", "Exposure %", PCT),
        ("notice_units", "Units on notice, not re-leased", COUNT), ("preleased_units", "Vacant units, pre-leased", COUNT),
        ("month_to_month_leases", "Month-to-month leases", COUNT), ("holdover_leases", "Leases past their end date (holdover)", COUNT),
        ("market_rent_psf", "Average market rent per sq ft", MONEY2), ("in_place_rent_psf", "Average in-place rent per sq ft (occupied)", MONEY2),
        ("recent_leases", RECENT["count"], COUNT), ("recent_lease_avg_rent", RECENT["avg"], MONEY),
        ("balances_owed", "Balances owed (total)", MONEY),
    ):
        rows.append((key, name, summary(name, fmt)))
    # Added Dec 2026 (short statements). On a T-12 these equal the t12_* values; on a 3-11 month statement they are
    # the months x 12/n and the t12_* rows stay blank, so a model pointed at t12_noi never shows a partial year as a full one.
    rows += [
        ("statement_months", "Months in the operating statement (12 = full T-12)", lambda: (None, rep.t12.n_months if rep.t12 else None, COUNT)),
        ("annualized_total_income", "Total income, annualized (T-12, or months x 12/n)", os("income", "os_t12_col")),
        ("annualized_total_opex", "Total operating expenses, annualized", os("expense", "os_t12_col")),
        ("annualized_noi", "NOI, annualized", os("noi", "os_t12_col")),
        ("annualized_net_rental_income", "Net rental income, annualized", os("net_rental_income", "os_t12_col")),
    ]
    # Added Dec 2026 (concessions and other charges on the rent roll). Blank when the rent roll has neither.
    from .rentroll import CONC
    for key, name, fmt in (
        ("concession_units", CONC["count"], COUNT), ("concessions_monthly", CONC["total"], MONEY),
        ("effective_rent_monthly", CONC["effective"], MONEY), ("avg_effective_rent", CONC["avg_effective"], MONEY),
        ("concessions_pct", CONC["pct"], PCT), ("other_charges_monthly", CONC["other"], MONEY),
        ("other_charges_per_unit", CONC["other_per_unit"], MONEY),
    ):
        rows.append((key, name, summary(name, fmt)))

    # Added Dec 2026 (bedroom mix). Blank when no unit shows a bedroom count, or the deal has none of that size.
    def bed(label: str, col: int, field: str, fmt: str):
        def get():
            if label not in ctx.bed_cells:
                return None, None, fmt
            r, row = ctx.bed_cells[label]
            return f"'Unit Mix'!${get_column_letter(col)}${r}", row[field], fmt
        return get

    rows += [("total_bedrooms", "Total bedrooms (studio = 0)", summary("Total bedrooms", COUNT)),
             ("market_rent_per_bedroom", "Average market rent per bedroom", summary("Average market rent per bedroom", MONEY))]
    for label, key in (("Studio", "studio"), ("1 bed", "1bed"), ("2 bed", "2bed"), ("3 bed", "3bed"), ("4+ bed", "4bed_plus")):
        rows += [(f"units_{key}", f"Units, {label}", bed(label, 2, "Units", COUNT)),
                 (f"avg_market_rent_{key}", f"Average market rent, {label}", bed(label, 7, "Avg market rent", MONEY)),
                 (f"avg_in_place_rent_{key}", f"Average in-place rent (occupied), {label}", bed(label, 8, "Avg in-place rent (occupied)", MONEY))]
    # Added Dec 2026 (rollover in dollars).
    from .rentroll import EXP
    for key, name, fmt in (("leases_expiring_12m", EXP["count"], COUNT), ("rent_expiring_12m", EXP["rent"], MONEY),
                           ("rent_expiring_12m_pct", EXP["pct"], PCT), ("rent_mtm_holdover_pct", EXP["mtm_pct"], PCT)):
        rows.append((key, name, summary(name, fmt)))
    # Added Dec 2026 (trade-outs). Blank unless the rent roll has a prior rent, move-in or lease type column.
    from .rentroll import trade_name
    for kind, k in (("New", "new"), ("Renewal", "renewal"), ("All", "recent")):
        for what, fmt in (("count", COUNT), ("avg", MONEY), ("dollars", MONEY), ("pct", PCT)):
            key = {"count": f"{k}_leases_90d", "avg": f"{k}_lease_avg_rent_90d", "dollars": f"trade_out_{k}_dollars", "pct": f"trade_out_{k}_pct"}[what]
            rows.append((key, trade_name(kind, what), summary(trade_name(kind, what), fmt)))
    from .rentroll import DATE_CHECK_METRIC
    rows.append(("lease_date_issues", DATE_CHECK_METRIC, summary(DATE_CHECK_METRIC, COUNT)))
    return rows


def _model_link_tab(book: Book, ctx: Ctx) -> None:
    ws = book.sheet("Model Link")
    _header_row(ws, 1, ["Key", "What it is", "Value", "Name to use in your model"])
    for r, (key, desc, get) in enumerate(_link_rows(ctx), start=2):
        ref, v, fmt = get()
        book.value(ws, r, 1, key, color=GREY)
        book.value(ws, r, 2, desc, color=BLACK)
        if ref:
            book.formula(ws, r, 3, ref, v if v is not None else "", fmt)
        elif v is not None:
            book.value(ws, r, 3, v, fmt)
        else:
            ws.cell(row=r, column=3).font = _font(GREY)
        name = f"oyu_{key}"
        book.wb.defined_names[name] = DefinedName(name, attr_text=f"'Model Link'!$C${r}")
        book.value(ws, r, 4, name, color=GREY)
    ws.cell(row=1, column=6, value="Same row on every deal. Point your own model at these names (e.g. =oyu_t12_noi) or cells; blank = not in these files.").font = _font(GREY, italic=True)
    ws.freeze_panes = "A2"
    _widths(ws, [30, 48, 16, 30])


# ---------- entry point ----------

def build(report: Report) -> Book:
    book = Book()
    ctx = Ctx(report)
    summary = book.sheet("Summary", grid=False)
    _summary_tab(book, ctx, summary)  # reserves the metric rows so other tabs can link to them
    # Data tabs first (the other tabs' formulas point at them); sheets are put in reading order at the end.
    if report.rent_roll:
        _rent_roll_tab(book, ctx)
        _unit_mix_tab(book, ctx)
        if report.rent_roll.expirations:
            _expirations_tab(book, ctx)
    if report.t12:
        _mapped_tab(book, ctx)
        _operating_statement_tab(book, ctx)
    if report.checks and report.rent_roll and report.t12:
        _reconciliation_tab(book, ctx)
    if report.t12:
        _quick_underwrite_tab(book, ctx)
        _operating_build_tab(book, ctx)
        _pro_forma_tab(book, ctx)
        _deal_summary_tab(book, ctx)
        from .offer_tab import offer_tab  # the most you can pay at your return targets

        offer_tab(book, ctx)
        from .monthly_tab import monthly_tab  # the same cash flows by month

        monthly_tab(book, ctx)
    if getattr(report, "om", None) is not None:
        from .om_tab import broker_tab  # the offering memo tab lives in its own module

        broker_tab(book, ctx)
    if getattr(report, "docs", None):
        from .intake_tab import docs_tab  # tax bills, insurance and loan quotes

        docs_tab(book, ctx)
    if getattr(report, "ar", None) is not None:
        from .ar_tab import ar_tab  # the A/R aging tab

        ar_tab(book, ctx)
    if getattr(report, "market", None) is not None:
        from .market_tab import market_tab  # public market data and the firm's own market file

        market_tab(book, ctx)
    if report.rent_roll:
        from .analytics_tab import analytics_tab  # leasing, loss-to-lease, rollover, concessions, delinquency

        analytics_tab(book, ctx)
    _fill_summary_metrics(book, ctx)
    _flags_tab(book, ctx)
    _sources_tab(book, ctx)
    _model_link_tab(book, ctx)
    order = ["Summary", VAL_SHEET, "Offer Price", UW_SHEET, PF_SHEET, MC_SHEET, OB_SHEET, "Broker vs Actual", "Quotes and Bills", "Market", "Unit Mix", "Rent Roll Analytics", "AR Aging", RR_SHEET, "Lease Expirations", OS_SHEET, MAP_SHEET, "Reconciliation", "Flags", "Sources", "Model Link"]
    book.wb._sheets.sort(key=lambda ws: order.index(ws.title))
    book.wb.active = 0
    book.ctx = ctx  # type: ignore[attr-defined]  # fill.link_values reads the Model Link values from it
    return book


def to_workbook(report: Report, cached_values: bool = True) -> bytes:
    """The .xlsx bytes. cached_values=False leaves formulas without stored results (used by the recalculation test)."""
    return build(report).save(with_cache=cached_values)
