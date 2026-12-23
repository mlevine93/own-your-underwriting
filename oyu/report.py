"""IC memo (Markdown and Word) from a finished Own Your Underwriting workbook.

The memo never computes or invents a number. It reads the values Excel (or LibreOffice) saved in the workbook, finds
each one by its row label, and prints it with the cell it came from (for example `Deal Summary!B17`). A blank cell
prints as a dash. Market data, comps and the deal thesis are left as clearly marked spaces for the deal team to write.

Rows are found by the text in their label column, not by fixed row numbers, so the memo keeps working as the
workbook grows. A label that isn't there prints as a dash with "not in this workbook".

This module needs only openpyxl. The Word file needs python-docx (imported only when you ask for .docx).
"""

from __future__ import annotations

import io
import os
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any

from openpyxl import load_workbook

DASH = "—"
LEGEND = (f"{DASH} means the cell is blank in the model: an input you haven't typed yet, or a number your files don't show. "
          "Nothing was filled in for you.")


# ---------------------------------------------------------------- formatting


def fmt_value(v: Any, number_format: str = "General", dollars: bool = False) -> str:
    """Show a saved cell value the way the workbook's own number format shows it."""
    if v is None or v == "":
        return DASH
    if isinstance(v, (datetime, date)):
        return (v.date() if isinstance(v, datetime) else v).isoformat()
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return str(v).strip() or DASH
    sections = (number_format or "General").split(";")
    if v == 0 and len(sections) >= 3 and re.sub(r'[\\"_()\s]', "", sections[2]) == "-":
        return "-"  # the workbook's own formats show a zero as a dash
    f = sections[0]
    if "%" in f:
        dec = _decimals(f.split("%")[0])
        s = f"{abs(v) * 100:,.{dec}f}%"
        if f.startswith("+"):
            return ("+" if v >= 0 else "-") + s
        return f"({s})" if v < 0 and "(" in (number_format or "") else ("-" + s if v < 0 else s)
    if '"x"' in f or f.endswith("x"):
        return f"{v:,.{_decimals(f)}f}x"
    if f == "General":
        dec = 0 if float(v).is_integer() or abs(v) >= 1000 else 2
    else:
        dec = _decimals(f)
    comma = "," if ("," in f or f == "General") else ""
    s = f"{abs(v):{comma}.{dec}f}"
    if float(s.replace(",", "")) == 0:
        return "0"  # rounds to nothing: no sign, no parentheses
    if dollars:
        s = "$" + s
    if f.startswith("+"):
        return ("+" if v > 0 else "-") + s
    return f"({s})" if v < 0 else s


def _decimals(f: str) -> int:
    m = re.search(r"\.(0+)", f)
    return len(m.group(1)) if m else 0


# ---------------------------------------------------------------- reading the workbook


@dataclass
class Fig:
    """One number (or word) from the workbook, with where it came from."""

    label: str
    value: Any
    ref: str  # "Deal Summary!B17", or "" when the row isn't in this workbook
    number_format: str = "General"
    dollars: bool = False

    @property
    def text(self) -> str:
        return fmt_value(self.value, self.number_format, self.dollars)

    @property
    def blank(self) -> bool:
        return self.value is None or self.value == ""

    @property
    def source(self) -> str:
        return self.ref or "not in this workbook"


@dataclass
class Table:
    title: str
    header: list[str]
    rows: list[list[Fig]]  # each cell is a Fig so every number keeps its cell
    note: str = ""


class NotRecalculated(ValueError):
    pass


def _col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


class Model:
    """A finished workbook, read by label. `data` is the .xlsx bytes, with the values Excel saved."""

    def __init__(self, data: bytes, name: str = "underwriting.xlsx"):
        self.name = name
        try:
            self.wb = load_workbook(io.BytesIO(data), data_only=True)
            formulas = load_workbook(io.BytesIO(data), read_only=True)
        except Exception as e:  # a damaged or non-Excel file: say so plainly
            raise ValueError(f"{name} isn't a readable .xlsx workbook ({type(e).__name__}).") from None
        if "Summary" not in self.wb.sheetnames:
            raise ValueError(f"{name} doesn't look like an Own Your Underwriting workbook (no Summary tab). "
                             "Run your rent roll and T-12 through oyu first, then fill in the yellow cells.")
        # A formula with no saved result means the file was written by a program that doesn't calculate
        # (openpyxl, some web tools). Reading it would print dashes where there should be numbers, so stop.
        self.missing_results = 0
        for ws in formulas.worksheets:
            if ws.title not in ("Summary", "Deal Summary", "Quick Underwrite", "Pro Forma"):
                continue
            vals = self.wb[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("=") and vals[c.coordinate].value is None:
                        # Formulas that return "" on purpose are saved as an empty string, not as nothing.
                        self.missing_results += 1
        formulas.close()
        if self.missing_results and self._looks_uncalculated():
            raise NotRecalculated(
                f"{name} has formulas without saved results, so the memo would show blanks where there are numbers. "
                "Open it in Excel (or LibreOffice), save, and run this again.")

    def _looks_uncalculated(self) -> bool:
        # The units count is a formula that always has a result when the workbook was calculated.
        f = self.find("Summary", "Total units", label_col=2, value_col=3)
        return f.ref != "" and f.value is None

    @property
    def is_portfolio(self) -> bool:
        """A portfolio workbook (oyu/portfolio_book.py): several properties, a Portfolio tab, no Quick Underwrite."""
        return PORT in self.wb.sheetnames

    # -- lookups

    def _rows(self, sheet: str):
        return self.wb[sheet] if sheet in self.wb.sheetnames else None

    def find(self, sheet: str, label: str, after: str | None = None, label_col: int = 1, value_col: int = 2,
             dollars: bool = False, as_label: str | None = None) -> Fig:
        """The value next to the first row whose label starts with `label` (below the row starting `after`)."""
        ws = self._rows(sheet)
        shown = as_label or label
        if ws is None:
            return Fig(shown, None, "")
        start = 1
        if after:
            r = self._row_of(ws, after, label_col)
            if r is None:
                return Fig(shown, None, "")
            start = r
        r = self._row_of(ws, label, label_col, start)
        if r is None:
            return Fig(shown, None, "")
        c = ws.cell(row=r, column=value_col)
        return Fig(shown, c.value, f"{sheet}!{_col(value_col)}{r}", c.number_format, dollars)

    @staticmethod
    def _row_of(ws, label: str, col: int, start: int = 1) -> int | None:
        want = label.strip().lower()
        for r in range(start, ws.max_row + 1):
            v = ws.cell(row=r, column=col).value
            if isinstance(v, str) and v.strip().lower().startswith(want):
                return r
        return None

    def header_row(self, sheet: str, first: str, col: int = 1, after: str | None = None) -> int | None:
        """The first row whose cell in `col` is exactly `first` (below the row starting `after`, when given)."""
        ws = self._rows(sheet)
        if ws is None:
            return None
        start = 1
        if after:
            start = self._row_of(ws, after, 1)
            if start is None:
                return None
        for r in range(start, ws.max_row + 1):
            if ws.cell(row=r, column=col).value == first:
                return r
        return None

    def block(self, sheet: str, header_first: str, title: str, header_col: int = 1, stop_at: str | None = None,
              cols: list[int] | None = None, dollars_cols: set[int] = frozenset(), note: str = "", after: str | None = None) -> Table | None:
        """A table that starts at a header row and runs until a blank label (or a label starting with `stop_at`)."""
        ws = self._rows(sheet)
        h = self.header_row(sheet, header_first, header_col, after)
        if ws is None or h is None:
            return None
        if cols is None:
            cols = [c for c in range(1, ws.max_column + 1) if ws.cell(row=h, column=c).value not in (None, "")]
        header = [str(ws.cell(row=h, column=c).value) for c in cols]
        rows = []
        for r in range(h + 1, ws.max_row + 1):
            lab = ws.cell(row=r, column=cols[0]).value
            if lab in (None, ""):
                break
            if stop_at and isinstance(lab, str) and lab.startswith(stop_at):
                break
            rows.append([Fig(header[i], ws.cell(row=r, column=c).value, f"{sheet}!{_col(c)}{r}" if i else "",
                             ws.cell(row=r, column=c).number_format, c in dollars_cols) for i, c in enumerate(cols)])
        return Table(title, header, rows, note)

    def text(self, sheet: str, coord: str) -> str:
        ws = self._rows(sheet)
        v = ws[coord].value if ws is not None else None
        return fmt_value(v) if v not in (None, "") else ""


# ---------------------------------------------------------------- what goes in the memo


@dataclass
class Memo:
    title: str
    subtitle: str
    lines: list[str]  # the facts under the title (as-of date, T-12 period, flags)
    sections: list[tuple[str, list]] = field(default_factory=list)  # (heading, blocks)
    figs: list[Fig] = field(default_factory=list)  # every figure used, for the sources appendix


@dataclass
class Para:
    text: str


@dataclass
class Placeholder:
    """A space for the deal team to write. Never filled in by the tool."""

    text: str


@dataclass
class Bullets:
    items: list[str]


@dataclass
class Facts:
    """Label / value / source rows."""

    figs: list[Fig]


DS = "Deal Summary"
PORT = "Portfolio"
QU = "Quick Underwrite"
PF = "Pro Forma"
SU = "Summary"


def deal_figs(m: Model) -> dict[str, Fig]:
    """The headline numbers, keyed for the memo and the deck. Each is a Fig with its cell."""
    f = {
        "units": m.find(DS, "Units", as_label="Units"),
        "occupancy": m.find(DS, "Physical occupancy"),
        "avg_rent": m.find(DS, "Average in-place rent", dollars=True, as_label="Average in-place rent (occupied)"),
        "noi_t12": m.find(DS, "NOI (T-12)", dollars=True),
        "noi_uw": m.find(DS, "Underwritten NOI", dollars=True),
        "price": m.find(DS, "Price", after="Pricing and value", dollars=True, as_label="Purchase price"),
        "price_unit": m.find(DS, "Price per unit", dollars=True),
        "cap_t12": m.find(DS, "Going-in cap rate (T-12)"),
        "cap_t3": m.find(DS, "Going-in cap rate (T-3", as_label="Going-in cap rate (T-3 income)"),
        "target_cap": m.find(DS, "Your target cap rate"),
        "value_target": m.find(DS, "Value at your target cap rate", dollars=True),
        "value_unit": m.find(DS, "Value per unit at your target", dollars=True, as_label="Value per unit at your target cap"),
        "price_less_value": m.find(DS, "Price less value", dollars=True, as_label="Price less value (+ = paying more)"),
        "loan": m.find(DS, "Loan", after="Debt", dollars=True, as_label="Loan amount"),
        "ltv": m.find(DS, "Loan-to-value"),
        "debt_yield": m.find(DS, "Debt yield"),
        "dscr": m.find(DS, "DSCR, year 1"),
        "max_loan": m.find(DS, "Max loan", dollars=True, as_label="Max loan from your lender's limits"),
        "binding": m.find(DS, "Binding limit"),
        "hold": m.find(DS, "Hold period (years)"),
        "breakeven": m.find(DS, "Breakeven occupancy, year 1"),
        "irr_unlev": m.find(DS, "Unlevered IRR", after="Returns, base case"),
        "irr_lev": m.find(DS, "Levered IRR", after="Returns, base case"),
        "em": m.find(DS, "Equity multiple", after="Returns, base case"),
        "coc": m.find(DS, "Cash-on-cash, year 1"),
        "exit_cap": m.find(DS, "Exit cap rate", after="Returns, base case"),
        "sale_price": m.find(DS, "Sale price at exit", dollars=True),
        "dn_irr": m.find(DS, "Levered IRR", after="Returns, downside", as_label="Levered IRR, downside"),
        "dn_em": m.find(DS, "Equity multiple", after="Returns, downside", as_label="Equity multiple, downside"),
        "dn_dscr": m.find(DS, "Lowest DSCR", after="Returns, downside", as_label="Lowest DSCR during the hold, downside"),
        "flags": m.find(DS, "Flags", after="From your files", as_label="Flags"),
        # Sources and uses (PR 50) and the debt schedule (PR 54); older workbooks don't have these rows.
        "total_uses": m.find(DS, "Total uses", dollars=True),
        "equity": m.find(DS, "Equity required", dollars=True),
        "equity_pct": m.find(DS, "Equity % of total uses"),
        "io_years": m.find(DS, "Interest-only years"),
        "refi_year": m.find(DS, "Refinance at the end of year"),
        "refi_proceeds": m.find(DS, "Net refinance proceeds", dollars=True),
        # GP / LP waterfall (PR 63) and value-add (PR 64); blank until typed, missing in older workbooks.
        "lp_irr": m.find(DS, "LP IRR", after="GP / LP waterfall"),
        "lp_em": m.find(DS, "LP equity multiple", after="GP / LP waterfall"),
        "gp_irr": m.find(DS, "GP IRR", after="GP / LP waterfall"),
        "gp_promote": m.find(DS, "GP promote earned", after="GP / LP waterfall", dollars=True),
        "va_proven": m.find(DS, "Proven renovation premium", after="Value-add", dollars=True),
        "va_uw": m.find(DS, "Renovation premium you underwrote", after="Value-add", dollars=True),
    }
    return f


def rent_roll_figs(m: Model) -> list[Fig]:
    s = lambda label, **k: m.find(SU, label, label_col=2, value_col=3, **k)
    return [
        s("Total units"), s("Occupied units"), s("Vacant units"), s("Physical occupancy"), s("Leased %"), s("Exposure %"),
        s("Average market rent", dollars=True), s("Average in-place rent (occupied)", dollars=True),
        s("Loss-to-lease %"), s("Average unit size (sq ft)"),
        s("Leases expiring in the next 12 months"), s("% of in-place rent expiring in the next 12 months"),
        s("% of in-place rent month-to-month or past lease end"),
    ]


def t12_figs(m: Model) -> list[Fig]:
    s = lambda label, **k: m.find(SU, label, label_col=2, value_col=3, **k)
    # Short statements (T-6 etc.) name their own period, so match on the start of the label only.
    return [
        s("Total income (T-", dollars=True, as_label=_label(m, "Total income (T-")),
        s("Total operating expenses (T-", dollars=True, as_label=_label(m, "Total operating expenses (T-")),
        s("NOI (T-", dollars=True, as_label=_label(m, "NOI (T-")),
        s("Expense ratio", as_label=_label(m, "Expense ratio")),
        s("NOI per unit", dollars=True, as_label=_label(m, "NOI per unit")),
        s("Operating expenses per unit", dollars=True, as_label=_label(m, "Operating expenses per unit")),
        s("NOI (T-3 annualized)", dollars=True),
    ]


def _label(m: Model, start: str) -> str:
    ws = m._rows(SU)
    r = m._row_of(ws, start, 2) if ws is not None else None
    return str(ws.cell(row=r, column=2).value) if r else start


def assumption_figs(m: Model) -> list[Fig]:
    if m.is_portfolio:
        o = lambda label, **k: m.find(PORT, label, **k)  # noqa: E731
        p = lambda label, **k: m.find(PF, label, **k)  # noqa: E731
        return [
            o("Portfolio purchase price", dollars=True), o("Portfolio loan amount", dollars=True),
            o("Split the price and loan by", as_label="Price and loan split by (blank = NOI)"),
            p("Interest rate"), p("Amortization (years)"), p("Interest-only years"),
            p("Replacement reserves", dollars=True, as_label="Replacement reserves ($ per unit per year)"),
            p("Income growth per year"), p("Expense growth per year"), p("Exit cap rate"), p("Selling costs"),
            p("Closing costs at purchase", dollars=True),
        ]
    q = lambda label, **k: m.find(QU, label, **k)
    p = lambda label, **k: m.find(PF, label, **k)
    return [
        q("Purchase price", dollars=True), q("Loan amount", dollars=True), q("Interest rate"), q("Amortization (years)"),
        q("Management fee"), q("Real estate taxes, year 1", dollars=True), q("Insurance, year 1", dollars=True),
        q("Replacement reserves", dollars=True, as_label="Replacement reserves ($ per unit per year)"),
        p("Income growth per year"), p("Expense growth per year"), p("Exit cap rate"), p("Selling costs"),
        p("Closing costs at purchase", dollars=True),
    ]


PF_ROWS = ["Total income", "Operating expenses", "Net operating income", "Replacement reserves", "Capital spending",
           "Cash flow before debt service", "Debt service", "Cash flow after debt service"]


def present(*figs: Fig) -> list[Fig]:
    """The figures the workbook has, or none at all when every one of them is blank (an optional block not used)."""
    have = [f for f in figs if f.ref]
    return have if any(not f.blank for f in have) else []


def _hold_years(m: Model) -> int | None:
    """The hold in use, from the Deal Summary row (older workbooks have none: show every year)."""
    v = m.find(DS, "Hold period (years)").value
    return int(v) if isinstance(v, (int, float)) and 1 <= v <= 10 else None


def pro_forma_table(m: Model) -> Table | None:
    """Years 1 to the hold (cash flows after the sale are 0, so later years would only add noise)."""
    ws = m._rows(PF)
    if ws is None:
        return None
    h = None
    for r in range(1, ws.max_row + 1):
        if any(ws.cell(row=r, column=c).value == "Year 1" for c in range(2, 10)):
            h = r
            break
    if h is None:
        return None
    ycols = [c for c in range(2, ws.max_column + 1)
             if isinstance(ws.cell(row=h, column=c).value, str) and re.fullmatch(r"Year ([1-9]|10)", ws.cell(row=h, column=c).value)]
    hold = _hold_years(m)
    if hold:
        ycols = [c for c in ycols if int(str(ws.cell(row=h, column=c).value).split()[1]) <= hold]
    rows = []
    for lab in PF_ROWS:
        r = m._row_of(ws, lab, 1, h + 1)
        if r is None:
            continue
        name = str(ws.cell(row=r, column=1).value)
        rows.append([Fig("", name, "")] + [Fig(ws.cell(row=h, column=c).value, ws.cell(row=r, column=c).value,
                                                f"{PF}!{_col(c)}{r}", ws.cell(row=r, column=c).number_format) for c in ycols])
    if not rows:
        return None
    return Table("Pro forma", [""] + [ws.cell(row=h, column=c).value for c in ycols], rows)


def exit_cap_table(m: Model) -> Table | None:
    """Exit cap sensitivity rows, only when the user set a step (otherwise every row is blank)."""
    ws = m._rows(PF)
    if ws is None:
        return None
    h = m._row_of(ws, "Exit cap", 1)
    while h is not None and ws.cell(row=h, column=1).value != "Exit cap":
        h = m._row_of(ws, "Exit cap", 1, h + 1)
    if h is None:
        return None
    irr_col = next((c for c in range(2, ws.max_column + 1) if ws.cell(row=h, column=c).value == "Levered IRR"), None)
    if irr_col is None:
        return None
    rows = []
    for r in range(h + 1, h + 12):
        cap = ws.cell(row=r, column=1)
        if not isinstance(cap.value, (int, float)):
            continue
        irr = ws.cell(row=r, column=irr_col)
        rows.append([Fig("Exit cap", cap.value, f"{PF}!A{r}", cap.number_format),
                     Fig("Levered IRR", irr.value, f"{PF}!{_col(irr_col)}{r}", irr.number_format)])
    return Table("Exit cap sensitivity (levered IRR)", ["Exit cap", "Levered IRR"], rows) if rows else None


def two_way_tables(m: Model) -> list[Table]:
    """The price x exit cap grids (levered IRR, equity multiple), found by their titles on the Pro Forma tab; only when
    both steps are typed (otherwise every cell is blank). Each cell keeps its own ref."""
    ws = m._rows(PF)
    if ws is None:
        return []
    out = []
    for title, name in (("Levered IRR: price", "Levered IRR by price and exit cap"),
                        ("Equity multiple: price", "Equity multiple by price and exit cap")):
        h = next((r for r in range(1, ws.max_row + 1) if str(ws.cell(row=r, column=1).value or "").startswith(title)), None)
        if h is None:
            continue
        caps = [ws.cell(row=h, column=c) for c in range(2, 7)]
        if not all(isinstance(c.value, (int, float)) for c in caps):
            continue
        rows = []
        for r in range(h + 1, h + 6):
            price = ws.cell(row=r, column=1)
            if not isinstance(price.value, (int, float)):
                break
            rows.append([Fig("Price", price.value, f"{PF}!A{r}", price.number_format, dollars=True)] +
                        [Fig(name, ws.cell(row=r, column=c).value, f"{PF}!{_col(c)}{r}", ws.cell(row=r, column=c).number_format)
                         for c in range(2, 7)])
        if len(rows) == 5:
            out.append(Table(name, ["Price / exit cap"] + [fmt_value(c.value, c.number_format) for c in caps], rows))
    return out


def operating_table(m: Model) -> Table | None:
    """Category totals from the Operating Statement tab: T-12, T-3 annualized and per unit."""
    ws = m._rows("Operating Statement")
    h = m.header_row("Operating Statement", "Category")
    if ws is None or h is None:
        return None
    want = {}
    for c in range(2, ws.max_column + 1):
        v = ws.cell(row=h, column=c).value
        if isinstance(v, str) and (re.fullmatch(r"T-\d+", v) or "annualized" in v or v.startswith("Per unit")):
            want.setdefault(v, c)
    cols = list(want.values())[:3]
    if not cols:
        return None
    header = ["Category"] + [ws.cell(row=h, column=c).value for c in cols]
    rows = []
    for r in range(h + 1, ws.max_row + 1):
        lab = ws.cell(row=r, column=1).value
        if isinstance(lab, str) and lab.startswith("Tie-out"):
            break
        if not isinstance(lab, str) or all(ws.cell(row=r, column=c).value in (None, "") for c in cols):
            continue
        rows.append([Fig("Category", lab, "")] + [Fig(header[i + 1], ws.cell(row=r, column=c).value, f"Operating Statement!{_col(c)}{r}",
                                                       ws.cell(row=r, column=c).number_format) for i, c in enumerate(cols)])
    return Table("Operating statement by category", header, rows) if rows else None


def unit_mix_table(m: Model) -> Table | None:
    t = m.block("Unit Mix", "Floorplan", "Unit mix")
    if t is None:
        return None
    keep = [i for i, h in enumerate(t.header) if h in ("Floorplan", "Units", "Occupancy", "Avg sq ft", "Avg market rent",
                                                        "Avg in-place rent (occupied)", "Loss-to-lease % (occupied)")]
    return Table(t.title, [t.header[i] for i in keep], [[r[i] for i in keep] for r in t.rows])


BVA = "Broker vs Actual"


def broker_tables(m: Model) -> list[Table]:
    """The Broker vs Actual tab (only when an offering memo was read): facts, then the broker's financials."""
    out = []
    facts = m.block(BVA, "What the OM says", "What the OM says vs your files", cols=[1, 2, 3, 4, 5])
    if facts:
        out.append(facts)
    fin = m.block(BVA, "Line", "Broker's financials vs your operating statement")
    if fin:
        # Drop the "Where in the OM" text column from the table itself; its refs are the cells' own refs anyway.
        keep = [i for i, h in enumerate(fin.header) if h != "Where in the OM"]
        out.append(Table(fin.title, [fin.header[i] for i in keep], [[r[i] for i in keep] for r in fin.rows]))
    return out


PORT_ROWS = ["Units", "Physical occupancy", "Average in-place rent (occupied)", "NOI (", "Share of portfolio NOI",
             "Allocated price", "Price per unit", "Going-in cap rate", "Allocated loan", "Loan-to-value", "Debt yield"]


PORT_OPS_ROWS = ["Total income (", "Total operating expenses (", "NOI (", "NOI per unit", "Expense ratio"]


def portfolio_table(m: Model, labels: list[str] | None = None, title: str = "Properties in the portfolio", sheet: str = PORT) -> Table | None:
    """One column per property and a Portfolio column, from the Portfolio tab (each cell with its own ref)."""
    ws = m._rows(sheet)
    h = m.header_row(sheet, "Metric")
    if ws is None or h is None:
        return None
    last = next((c for c in range(2, ws.max_column + 1) if ws.cell(row=h, column=c).value == "Portfolio"), None)
    name_r = m._row_of(ws, "Property", 1, h + 1)
    if last is None or name_r is None:
        return None
    cols = list(range(2, last + 1))
    header = [""] + [str(ws.cell(row=name_r, column=c).value or ws.cell(row=h, column=c).value) for c in cols[:-1]] + ["Portfolio"]
    rows = []
    for lab in labels or PORT_ROWS:
        r = m._row_of(ws, lab, 1, h + 1)
        if r is None:
            continue
        rows.append([Fig("", str(ws.cell(row=r, column=1).value), "")] +
                    [Fig(header[i + 1], ws.cell(row=r, column=c).value, f"{sheet}!{_col(c)}{r}", ws.cell(row=r, column=c).number_format,
                         dollars=(any(w in lab.lower() for w in ("price", "loan", "rent", "income", "expenses", "concessions", "balances"))
                                  and "%" not in lab and "share" not in lab.lower()) or lab.startswith("NOI"))
                     for i, c in enumerate(cols)])
    return Table(title, header, rows) if rows else None


AN = "Rent Roll Analytics"
PORT_AN_ROWS = ["Leased %", "Recent leases vs their market rent", "Trade-out vs prior lease, recent leases",
                "Rent month-to-month or past lease end (%", "Rent rolling in the next 90 days, incl. month-to-month (%",
                "% of in-place rent expiring in the next 12 months", "Concessions burning off in the next 12 months (%",
                "Top 5 balances, share of all owed"]


def analytics_figs(m: Model, short: bool = False) -> list[Fig]:
    """The key figures on the Rent Roll Analytics tab that have a value (a blank = the files don't show it)."""
    from .analytics_tab import KEY, SHORT as AN_SHORT

    out = []
    for k, label in KEY.items():
        f = m.find(AN, label, as_label=AN_SHORT[k] if short else label, dollars=k in ("ltl", "burn", "owed"))
        if f.ref and f.value not in (None, ""):
            out.append(f)
    return out


def ltl_plan_table(m: Model) -> Table | None:
    """Loss-to-lease by floorplan from the Rent Roll Analytics tab."""
    t = m.block(AN, "Floorplan", "Loss-to-lease by floorplan", after="Loss-to-lease by floorplan", stop_at="Negative",
                dollars_cols={3, 4, 5, 7})
    if t is None or not t.rows:
        return None
    keep = [i for i, h in enumerate(t.header) if h in ("Floorplan", "Units", "Loss-to-lease (monthly)", "Loss-to-lease %",
                                                        "Share of total loss-to-lease")]
    rows = [[r[i] for i in keep] for r in t.rows]
    for r in rows:  # the total row's share column holds the tie-out check, not a number
        if isinstance(r[-1].value, str):
            r[-1] = Fig(r[-1].label, None, "")
    return Table(t.title, [t.header[i] for i in keep], rows)


def analytics_section(m: Model) -> tuple[list[Fig], list[Table]]:
    if m.is_portfolio:
        t = portfolio_table(m, PORT_AN_ROWS, "Rent roll analytics by property", sheet=AN)
        return [], [t] if t else []
    lt = ltl_plan_table(m)
    return analytics_figs(m), [lt] if lt else []


MK = "Market"
MK_DOLLARS = ("income", "rent", "fmr2", "file_rent", "file_eff_rent")


def market_figs(m: Model, short: bool = False) -> list[Fig]:
    """Headline figures from the Market tab (only when market data was pulled or a market file was read). Each keeps
    its cell; the tab has its geography, data year and source beside it. Blank rows are left out, never estimated."""
    from .market_tab import KEY, SHORT as MK_SHORT

    ws = m._rows(MK)
    out = []
    if ws is None:
        return out
    for k, label in KEY.items():
        f = m.find(MK, label, dollars=k in MK_DOLLARS)
        if not f.ref or not isinstance(f.value, (int, float)):
            continue
        shown = MK_SHORT[k] if short else str(ws.cell(row=int(f.ref.split("!B")[1]), column=1).value)
        out.append(Fig(shown, f.value, f.ref, f.number_format, f.dollars))
    return out


def market_rent_table(m: Model) -> Table | None:
    """The Market tab's "Your rent roll vs public rent figures" block: avg in-place rent next to HUD Fair Market Rent by
    bedroom count and the Census median gross rent. Each number keeps its cell; a blank keeps the tab's reason."""
    from .market_tab import COMPARE_TITLE

    t = m.block(MK, "Bedrooms", "Your rents vs public rent figures", after=COMPARE_TITLE, cols=[1, 3, 4, 5, 6, 7],
                dollars_cols={3, 5, 6},
                note="Contract rents (yours) vs gross rents incl. utilities (HUD, Census); context, not comps. Sources and years "
                     "are on the Market tab.")
    return t if t and t.rows else None


def review_items(m: Model) -> list[tuple[str, str, str]]:
    """Errors and warnings from the Flags tab: (severity, message, cell). A portfolio's Flags tab also names the property."""
    ws = m._rows("Flags")
    out = []
    if ws is None:
        return out
    by_property = ws.cell(row=1, column=2).value == "Property"
    for r in range(2, ws.max_row + 1):
        sev = ws.cell(row=r, column=1).value
        if sev not in ("error", "warning"):
            continue
        if by_property:
            out.append((sev, f"{ws.cell(row=r, column=2).value}: {ws.cell(row=r, column=4).value or ''}", str(ws.cell(row=r, column=5).value or "")))
        else:
            out.append((sev, str(ws.cell(row=r, column=3).value or ""), str(ws.cell(row=r, column=4).value or "")))
    return out


OFFER = "Offer Price"


def offer_figs(m: Model) -> tuple[list[Fig], Table | None, str]:
    """The Offer Price tab when it holds an offer: headline figures, the targets table, and a warning when inputs on
    the Inputs Log are still the starter placeholders. ([], None, "") for a workbook with no targets typed."""
    top = m.find(OFFER, "Max offer that hits every target", dollars=True)
    if not isinstance(top.value, (int, float)):
        return [], None, ""
    figs = [top, m.find(OFFER, "The target that sets it"), m.find(OFFER, "Offer per unit", dollars=True), m.find(OFFER, "Loan at the offer", dollars=True),
            m.find(OFFER, "Loan set by", after="Loan at the offer"), m.find(OFFER, "Equity at the offer", dollars=True),
            m.find(OFFER, "Asking price", dollars=True), m.find(OFFER, "Offer vs asking price"),
            m.find(OFFER, "Measure the IRR targets on", as_label="IRR targets measured on"),
            m.find(DS, "Monthly levered IRR"), m.find(DS, "Capital spending set aside at closing", dollars=True),
            m.find(DS, "Capital spending paid with new equity later", dollars=True), m.find(DS, "Months cash flow falls short")]
    figs = [f for f in figs if not (f.label.startswith(("Capital spending", "Months cash")) and f.value == 0)]
    t = m.block(OFFER, "Return target", "What each target allows", cols=[1, 2, 3, 4, 5], dollars_cols={3, 4}, stop_at="Yield on cost: measured")
    if t:
        t.rows = [r for r in t.rows if not r[1].blank]
    log = m.wb["Inputs Log"] if "Inputs Log" in m.wb.sheetnames else None
    n = sum(str(r[3] or "").startswith("Placeholder") for r in log.iter_rows(min_row=7, max_col=4, values_only=True) if len(r) > 3) if log else 0
    warn = f"{n} input(s) behind this offer are still round-number placeholders (red on the Inputs Log tab). Replace them before anyone relies on it." if n else ""
    return [f for f in figs if not f.blank], t if t and t.rows else None, warn


def build_memo(m: Model) -> Memo:
    d = deal_figs(m)
    prop = m.text(SU, "B5") or "Property name not printed in the files"
    as_of, period = m.text(SU, "B6"), m.text(SU, "B7")
    lines = [f"Rent roll as of: {as_of or DASH}", f"Operating statement: {period or DASH}",
             f"Model: {m.name}", f"Flags: {d['flags'].text}"]
    port = m.is_portfolio
    n_props = m.find(DS, "Properties").value if port else None
    memo = Memo(prop, f"Investment committee memo: a portfolio of {n_props} properties" if port and n_props else "Investment committee memo", lines)
    used: list[Fig] = []

    def facts(figs: list[Fig]) -> Facts:
        if port:  # a portfolio workbook has no unit mix, T-3 or debt sizing rows: leave them out rather than print dashes
            figs = [f for f in figs if f.ref]
        used.extend(figs)
        return Facts(figs)

    memo.sections.append(("Recommendation", [
        Placeholder("Deal team: state the ask (approve / pass / approve with conditions), the price and the "
                    "key terms. Write it after reviewing the numbers below."),
        facts([d["price"], d["price_unit"], d["cap_t12"], d["noi_uw"], d["irr_lev"], d["em"], d["dscr"]]),
    ]))
    of, ot, warn = offer_figs(m)
    if of:
        memo.sections.append(("Offer price", [
            Para("The most this deal supports with every return target met, solved on the Offer Price tab from the inputs typed in the model. "
                 "It moves with those inputs; it isn't a valuation."),
            *([Para(warn)] if warn else []), facts(of), *([ot] if ot else []),
        ]))
    memo.sections.append(("Investment thesis", [
        Placeholder("Deal team: why this deal, why now, and what has to be true. This tool doesn't write the thesis."),
    ]))
    pt = portfolio_table(m) if port else None
    if pt:
        memo.sections.append(("Properties in the portfolio", [
            Para("Each property as its own files show it, and the price and loan split across them (Portfolio tab). "
                 "Each property's full model is in its own workbook."),
            pt,
        ]))
    rr = rent_roll_figs(m)
    sec = [facts(rr)]
    um = unit_mix_table(m)
    if um:
        sec.append(um)
    memo.sections.append(("Property and rent roll", sec))
    an_figs, an_tables = analytics_section(m)
    if an_figs or an_tables:
        memo.sections.append(("Rent roll analytics", [
            Para("Leasing, rollover, concessions and delinquency from the Rent Roll Analytics tab. Recent leases are compared with "
                 "in-place rents of the same floorplan; a trade-out against the prior lease shows only where the rent roll prints a prior rent. "
                 "Anything the files don't show is left out, never estimated."),
            *([facts(an_figs)] if an_figs else []),
            *an_tables,
        ]))
    sec = [facts(t12_figs(m))]
    ot = operating_table(m) or (portfolio_table(m, PORT_OPS_ROWS, "Operations by property") if port else None)
    if ot:
        sec.append(ot)
    memo.sections.append(("In-place operations", sec))
    bt = broker_tables(m)
    if bt:
        memo.sections.append(("Broker vs actual", [
            Para("What the offering memo says, as printed, next to your rent roll and T-12. Broker numbers never change the model."),
            *bt,
        ]))
    memo.sections.append(("Key assumptions (typed in the model)", [
        Para("These are the yellow input cells. A dash means it wasn't typed, so the model assumed nothing for it."),
        facts(assumption_figs(m)),
    ]))
    pf = pro_forma_table(m)
    sec = [pf] if pf else [Para("No Pro Forma tab in this workbook.")]
    va = present(d["va_proven"], d["va_uw"])
    if va:
        sec.append(Para("Renovation premium: what the rent roll proves (renovated vs classic units) next to what you underwrote."))
        sec.append(facts(va))
    sec.append(Placeholder("Deal team: business plan (renovations, rent growth, expense changes) and why the inputs above are reasonable."))
    memo.sections.append(("Business plan and pro forma", sec))
    memo.sections.append(("Valuation", [facts([d["target_cap"], d["value_target"], d["value_unit"], d["price_less_value"],
                                               d["cap_t3"]])]))
    debt = [d["loan"], d["ltv"], d["debt_yield"], d["dscr"], d["max_loan"], d["binding"]]
    debt += [f for f in (d["breakeven"],) if f.ref]
    debt += [f for f in (d["io_years"], d["refi_year"], d["refi_proceeds"]) if f.ref]  # only where the workbook has them
    memo.sections.append(("Debt", [facts(debt)]))
    su = [f for f in (d["total_uses"], d["equity"], d["equity_pct"]) if f.ref]
    if su:
        memo.sections.append(("Sources and uses", [facts(su)]))
    sec = [facts([f for f in (d["hold"],) if f.ref] + [d["irr_unlev"], d["irr_lev"], d["em"], d["coc"], d["exit_cap"], d["sale_price"],
                  d["dn_irr"], d["dn_em"], d["dn_dscr"]])]
    wf = present(d["lp_irr"], d["lp_em"], d["gp_irr"], d["gp_promote"])
    if wf:
        sec.append(Para("GP / LP waterfall (base case)."))
        sec.append(facts(wf))
    ec = exit_cap_table(m)
    if ec:
        sec.append(ec)
    sec += two_way_tables(m)
    memo.sections.append(("Returns", sec))
    mk = market_figs(m)
    if mk or market_rent_table(m):
        memo.sections.append(("Market (public data and your market file)", [
            Para("From the Market tab: free public data for the property's county (Census, BLS, HUD, FRED) and, where given, the firm's own "
                 "market export, as printed. Each figure's geography, data year and source sit beside it on the tab. Nothing here is a "
                 "forecast, and none of it feeds the model."),
            facts(mk),
            *([Para("Your rents next to public rent figures. Yours are contract rents from the rent roll; HUD Fair Market Rents "
                    "and the Census median are gross rents (rent plus tenant-paid utilities), HUD's for recent movers across the "
                    "whole FMR area and the Census median for every rented home of every size. Context, not comps; nothing "
                    "is adjusted."), rt] if (rt := market_rent_table(m)) else []),
            Placeholder("Deal team: submarket view and rent/sale comps, each with its source and date."),
        ]))
    else:
        memo.sections.append(("Market and comps", [
            Placeholder("Deal team: market, submarket and rent/sale comps, each with its source and date. "
                        "No market data was pulled for this model, and the tool never estimates it."),
        ]))
    items = review_items(m)
    sec = [Para("Errors and warnings from the Flags tab. Clear each one before relying on the numbers.")]
    sec.append(Bullets([f"{sev.capitalize()}: {msg}" + (f" ({cell})" if cell else "") for sev, msg, cell in items]
                       or ["None. Every check on the Flags tab passed or is info only."]))
    sec.append(Placeholder("Deal team: other risks and how each is handled."))
    memo.sections.append(("Risks and items to review", sec))
    memo.figs = used + [c for t in (pt, um, *an_tables, ot, pf, ec, *bt) if t for row in t.rows for c in row if c.ref]
    return memo


# ---------------------------------------------------------------- Markdown


def _md_escape(s: str) -> str:
    return s.replace("|", "\\|")


def to_markdown(memo: Memo) -> str:
    out = [f"# {memo.title}", "", f"**{memo.subtitle}**", ""]
    out += [f"- {line}" for line in memo.lines]
    out += ["", f"_{LEGEND} Every number is a value saved in the model; the Source column names its cell._", ""]
    for heading, blocks in memo.sections:
        out += [f"## {heading}", ""]
        for b in blocks:
            if isinstance(b, Para):
                out += [b.text, ""]
            elif isinstance(b, Placeholder):
                out += [f"> _[{b.text}]_", ""]
            elif isinstance(b, Bullets):
                out += [f"- {_md_escape(i)}" for i in b.items] + [""]
            elif isinstance(b, Facts):
                out += ["| Item | Value | Source |", "|---|--:|---|"]
                out += [f"| {_md_escape(f.label)} | {f.text} | {f.source} |" for f in b.figs] + [""]
            elif isinstance(b, Table):
                out += [f"**{b.title}**", ""]
                out += ["| " + " | ".join(_md_escape(str(h)) for h in b.header) + " |",
                        "|" + "|".join(["---"] + ["--:"] * (len(b.header) - 1)) + "|"]
                for row in b.rows:
                    out.append("| " + " | ".join(_md_escape(c.text) for c in row) + " |")
                refs = _ref_span(b)
                out += ["", f"_Source: {refs}_" if refs else "", ""]
    out += ["---", "", f"_{_footer(memo)}_", ""]
    return "\n".join(out)


def _footer(memo: Memo) -> str:
    """The last line of the memo. With a Market section, say where those figures came from instead of "no market data"."""
    market = any(h.startswith("Market (public data") for h, _ in memo.sections)
    return ("Built by Own Your Underwriting from the model above. Every number is a value saved in the model; "
            + ("market figures are public data or your own market file, each with its source on the Market tab. " if market
               else "nothing here is market data. ")
            + "Check the Flags tab before relying on them.")


def _ref_span(t: Table) -> str:
    """The cells a table came from, as a range per column (e.g. Unit Mix!B6:B9)."""
    if not t.rows:
        return ""
    spans = []
    for i in range(len(t.rows[0])):
        refs = [row[i].ref for row in t.rows if i < len(row) and row[i].ref]
        if not refs:
            continue
        sheet = refs[0].split("!")[0]
        first, last = refs[0].split("!")[1], refs[-1].split("!")[1]
        spans.append(f"{sheet}!{first}:{last}" if first != last else refs[0])
    return ", ".join(spans)


# ---------------------------------------------------------------- Word


INK, INK2, TEAL, LINE = "101820", "4a5361", "006778", "ddd8cc"


def to_docx(memo: Memo) -> bytes:
    try:
        from docx import Document
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
    except ImportError as e:  # pragma: no cover
        raise RuntimeError("The Word memo needs python-docx: pip install python-docx") from e

    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size, st.font.color.rgb = "Arial", Pt(10), RGBColor.from_string(INK)
    for name, size in (("Title", 24), ("Heading 1", 15), ("Heading 2", 12)):
        s = doc.styles[name]
        s.font.name, s.font.size, s.font.bold = "Arial", Pt(size), True
        s.font.color.rgb = RGBColor.from_string(INK if name == "Title" else TEAL)
        rpr = s.element.get_or_add_rPr()
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is not None:  # theme fonts would override Arial
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                fonts.attrib.pop(qn(a), None)
    # The built-in Title style draws a colored rule under the text; drop it (flat look, DESIGN.md).
    tp = doc.styles["Title"].element.get_or_add_pPr()
    for b in tp.findall(qn("w:pBdr")):
        tp.remove(b)

    doc.add_paragraph(memo.title, style="Title")
    p = doc.add_paragraph()
    r = p.add_run(memo.subtitle)
    r.bold = True
    for line in memo.lines:
        q = doc.add_paragraph(line)
        q.paragraph_format.space_after = Pt(0)
    q = doc.add_paragraph()
    q.paragraph_format.space_before = Pt(6)
    r = q.add_run(LEGEND + " Every number is a value saved in the model; the Source column names its cell.")
    r.italic, r.font.size, r.font.color.rgb = True, Pt(8.5), RGBColor.from_string(INK2)

    def shade(cell, hex_fill):
        tcpr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hex_fill)
        tcpr.append(shd)

    def borders(table):
        tblpr = table._tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{edge}")
            e.set(qn("w:val"), "single" if edge in ("top", "bottom", "insideH", "left", "right") else "nil")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:color"), LINE)
            b.append(e)
        tblpr.append(b)

    def grid(header: list[str], rows: list[list[str]], right: set[int]):
        t = doc.add_table(rows=1, cols=len(header))
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        borders(t)
        for i, h in enumerate(header):
            c = t.rows[0].cells[i]
            shade(c, INK)
            c.text = ""
            run = c.paragraphs[0].add_run(str(h))
            run.bold, run.font.size, run.font.color.rgb = True, Pt(9), RGBColor(255, 255, 255)
            c.paragraphs[0].paragraph_format.space_after = Pt(1)
            if i in right:
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                run = cells[i].paragraphs[0].add_run(v)
                run.font.size = Pt(9)
                cells[i].paragraphs[0].paragraph_format.space_after = Pt(1)
                if i == len(row) - 1 and header[-1] == "Source":
                    run.font.color.rgb, run.font.size = RGBColor.from_string(INK2), Pt(8)
                if i in right:
                    cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        doc.add_paragraph()

    for heading, blocks in memo.sections:
        doc.add_heading(heading, level=1)
        for b in blocks:
            if isinstance(b, Para):
                doc.add_paragraph(b.text)
            elif isinstance(b, Placeholder):
                t = doc.add_table(rows=1, cols=1)
                borders(t)
                shade(t.rows[0].cells[0], "fbf3dc")
                c = t.rows[0].cells[0]
                c.text = ""
                run = c.paragraphs[0].add_run(f"[{b.text}]")
                run.italic, run.font.color.rgb = True, RGBColor.from_string(INK2)
                c.add_paragraph("")
                doc.add_paragraph()
            elif isinstance(b, Bullets):
                for i in b.items:
                    doc.add_paragraph(i, style="List Bullet")
            elif isinstance(b, Facts):
                grid(["Item", "Value", "Source"], [[f.label, f.text, f.source] for f in b.figs], {1})
            elif isinstance(b, Table):
                doc.add_heading(b.title, level=2)
                grid([str(h) for h in b.header], [[c.text for c in row] for row in b.rows], set(range(1, len(b.header))))
                refs = _ref_span(b)
                if refs:
                    q = doc.add_paragraph()
                    r = q.add_run(f"Source: {refs}")
                    r.italic, r.font.size, r.font.color.rgb = True, Pt(8), RGBColor.from_string(INK2)
    q = doc.add_paragraph()
    r = q.add_run(_footer(memo))
    r.italic, r.font.size, r.font.color.rgb = True, Pt(8.5), RGBColor.from_string(INK2)
    doc.core_properties.title = f"{memo.title}: {memo.subtitle}"
    doc.core_properties.author = "Own Your Underwriting"
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- recalculating


def recalculate(data: bytes) -> bytes | None:
    """Open and save the workbook in LibreOffice (if installed) so every formula has a saved result. None if it can't."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice is None:
        return None
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "in.xlsx")
        out = os.path.join(d, "out")
        os.mkdir(out)
        with open(src, "wb") as f:
            f.write(data)
        try:
            subprocess.run([soffice, f"-env:UserInstallation=file://{d}/profile", "--headless", "--calc", "--convert-to",
                            "xlsx:Calc MS Excel 2007 XML", "--outdir", out, src], capture_output=True, timeout=180, check=False)
        except (OSError, subprocess.TimeoutExpired):
            return None
        p = os.path.join(out, "in.xlsx")
        if not os.path.exists(p):
            return None
        with open(p, "rb") as f:
            return f.read()


def load_model(data: bytes, name: str, recalc: bool = True) -> Model:
    """Read a finished workbook; if it has no saved results, recalculate it in LibreOffice when that's installed."""
    try:
        return Model(data, name)
    except NotRecalculated:
        if not recalc:
            raise
        fixed = recalculate(data)
        if fixed is None:
            raise
        return Model(fixed, name)


# ---------------------------------------------------------------- command line


def main(argv: list[str] | None = None) -> int:
    """oyu-report model.xlsx: write an IC memo (.docx and .md) and a deck (.pptx) next to the workbook."""
    import argparse
    import sys
    from pathlib import Path

    p = argparse.ArgumentParser(prog="oyu-report", description="Turn a finished Own Your Underwriting workbook into an IC memo "
                                "(Word and Markdown) and a presentation deck (PowerPoint). Every number is read from the "
                                "workbook with its cell; nothing is estimated or added.")
    p.add_argument("workbook", type=Path, help="The workbook oyu made, after you filled in the yellow cells and saved it in Excel")
    p.add_argument("--memo", type=Path, help="Word memo to write (default: '<workbook> IC memo.docx')")
    p.add_argument("--md", type=Path, help="Markdown memo to write (default: '<workbook> IC memo.md')")
    p.add_argument("--deck", type=Path, help="PowerPoint deck to write (default: '<workbook> IC deck.pptx')")
    p.add_argument("--only", choices=["memo", "md", "deck"], action="append", help="Write only these (repeatable)")
    a = p.parse_args(argv)
    wb = a.workbook
    try:
        m = load_model(wb.read_bytes(), wb.name)
    except (ValueError, OSError) as e:
        print(f"oyu-report: {e}", file=sys.stderr)
        return 2
    want = set(a.only or ["memo", "md", "deck"])
    base = wb.with_suffix("")
    memo = build_memo(m)
    written = []
    if "memo" in want:
        out = a.memo or Path(f"{base} IC memo.docx")
        out.write_bytes(to_docx(memo))
        written.append(out)
    if "md" in want:
        out = a.md or Path(f"{base} IC memo.md")
        out.write_text(to_markdown(memo), encoding="utf-8")
        written.append(out)
    if "deck" in want:
        from .deck import to_pptx

        out = a.deck or Path(f"{base} IC deck.pptx")
        out.write_bytes(to_pptx(m))
        written.append(out)
    for w in written:
        print(f"Wrote {w}")
    blanks = sum(1 for f in memo.figs if f.blank)
    print(f"{len(memo.figs) - blanks} numbers from the workbook, {blanks} blank (shown as a dash). "
          "The thesis, business plan and market sections are left for you to write.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
