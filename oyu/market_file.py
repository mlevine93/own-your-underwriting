"""Read a firm's own market export (the kind of table a paid market-data service lets subscribers download).

The firm already pays for that data, so we only read what its file prints: one row per period (a quarter, a month or
a year) with columns such as asking rent, effective rent, vacancy, inventory, under construction, deliveries,
absorption and rent growth. Columns are found by their header words, like the rent roll reader. Rows the file marks
as a forecast stay labeled "Forecast (your file)": the forecast is the vendor's, never ours, and we make none.

Rules: a header we don't recognize is listed (info), never guessed into a field. A "%" column whose numbers are
printed as points (5.2 for 5.2%) is divided by 100, and the conversion is said in a flag. A share or a growth rate
of a unit count ("Under Constr % of Inventory") is not that count, so it goes on the not-read list. A row whose period can't be
read is kept, with the period text as printed, and a warning.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from .model import Flag
from .readers import Cell, Grid, read_sheets

# field -> (label on our tab, number format, header test). Order matters: the first field whose test passes wins.
FIELDS: list[tuple[str, str, str]] = [
    ("period", "Period", ""),
    ("geography", "Geography", ""),
    ("asking_rent_sf", "Asking rent per sq ft", "$#,##0.00"),
    ("asking_rent", "Asking rent per unit", "$#,##0"),
    ("effective_rent_sf", "Effective rent per sq ft", "$#,##0.00"),
    ("effective_rent", "Effective rent per unit", "$#,##0"),
    ("eff_rent_growth", "Effective rent growth (as printed)", "0.0%"),
    ("rent_growth", "Asking rent growth (as printed)", "0.0%"),
    ("vacancy", "Vacancy", "0.0%"),
    ("occupancy", "Occupancy", "0.0%"),
    ("inventory", "Inventory (units)", "#,##0"),
    ("under_construction", "Under construction (units)", "#,##0"),
    ("deliveries", "Deliveries (units)", "#,##0"),
    ("absorption", "Net absorption (units)", "#,##0"),
    ("concessions", "Concessions", "0.0%"),
    ("forecast", "History or forecast", ""),
]
LABEL = {k: lab for k, lab in [(f, lab) for f, lab, _ in FIELDS]}
FMT = {f: fmt for f, _, fmt in FIELDS}
PCT = {"eff_rent_growth", "rent_growth", "vacancy", "occupancy", "concessions"}
UNITS = {"inventory", "under_construction", "deliveries", "absorption"}


def _field(header: str) -> str | None:
    h = re.sub(r"\s+", " ", header.lower()).strip()
    f = _name(h)
    if f in UNITS and re.search(r"%|\b(percent|percentage|pct|share|ratio|rate|growth|change|chg|yoy)\b|y/y", h):
        return None  # a share or a growth rate of the count, not the count
    return f


def _name(h: str) -> str | None:
    if not h:
        return None
    sf = bool(re.search(r"\b(psf|per sf|/ ?sf|per sq\.? ?ft|/ ?sq\.? ?ft|sq ft)\b", h))
    growth = bool(re.search(r"growth|change|chg|yoy|y/y|% ?ch", h))
    if re.fullmatch(r"(period|quarter|qtr|date|year|month|as of|time ?period)( ?\(.*\))?", h):
        return "period"
    if re.fullmatch(r"(geography|geography name|market|submarket|market name|submarket name|area)", h):
        return "geography"
    if re.search(r"forecast|projection|history ?/ ?forecast|data type|estimate type", h):
        return "forecast"
    if "rent" in h and "concession" not in h:
        eff = "effective" in h or re.search(r"\beff\b", h)
        if growth:
            return "eff_rent_growth" if eff else "rent_growth"
        if eff:
            return "effective_rent_sf" if sf else "effective_rent"
        if "asking" in h or "market" in h or re.fullmatch(r"(average |avg )?rent( per unit| / ?unit)?( \(\$\))?", h):
            return "asking_rent_sf" if sf else "asking_rent"
        return None
    if "vacan" in h and not growth:
        return "vacancy"
    if "occupan" in h and not growth:
        return "occupancy"
    if "under construction" in h or "under constr" in h or h.startswith("uc "):
        return "under_construction"
    if re.search(r"deliver|completion", h):
        return "deliveries"
    if "absorption" in h:
        return "absorption"
    if re.search(r"inventory|existing units|total units|stock", h):
        return "inventory"
    if "concession" in h:
        return "concessions"
    return None


@dataclass
class MarketRow:
    period: str
    period_ref: str
    forecast: bool
    values: dict[str, tuple[float, str]] = field(default_factory=dict)  # field -> (value, cell)


@dataclass
class MarketFile:
    name: str
    geography: tuple[str, str] | None  # (as printed, cell)
    columns: list[tuple[str, str, str]]  # (field, header as printed, header cell)
    rows: list[MarketRow]
    flags: list[Flag] = field(default_factory=list)

    @property
    def fields(self) -> list[str]:
        return [f for f, _, _ in self.columns if f not in ("period", "geography", "forecast")]

    @property
    def history(self) -> list[MarketRow]:
        return [r for r in self.rows if not r.forecast]

    @property
    def forecasts(self) -> list[MarketRow]:
        return [r for r in self.rows if r.forecast]


def _period_ok(text: str) -> bool:
    t = text.lower()
    return bool(re.search(r"\b(19|20)\d\d\b", t)) or bool(re.search(r"\b\d{1,2}/\d{1,2}/\d{2,4}\b", t))


def _header_row(grid: Grid) -> int | None:
    best, best_n = None, 0
    for i, row in enumerate(grid[:40]):
        got = {_field(c.text) for c in row if isinstance(c.value, str)} - {None}
        if "period" in got and len(got - {"period", "geography", "forecast"}) >= 1 and len(got) > best_n:
            best, best_n = i, len(got)
    return best


def read_market_file(data: bytes, name: str) -> MarketFile:
    for grid in read_sheets(data, name):
        h = _header_row(grid)
        if h is not None:
            return _read(grid, h, name)
    raise ValueError(f"{name}: no table with a Period column and at least one market column (asking rent, vacancy, "
                     "inventory, deliveries, absorption, rent growth...) was found.")


def _read(grid: Grid, h: int, name: str) -> MarketFile:
    flags: list[Flag] = []
    cols: dict[str, int] = {}
    printed: list[tuple[str, str, str]] = []
    unknown: list[str] = []
    for j, c in enumerate(grid[h]):
        if not isinstance(c.value, str) or not c.text:
            continue
        f = _field(c.text)
        if f and f not in cols:
            cols[f] = j
            printed.append((f, c.text, c.ref))
        elif f:
            unknown.append(f"{c.text} ({c.ref}, a second '{LABEL[f]}' column)")
        else:
            unknown.append(f"{c.text} ({c.ref})")
    if unknown:
        flags.append(Flag("info", "market", f"Market file: {len(unknown)} column(s) not read because their headers aren't ones we "
                          f"recognize: {'; '.join(unknown[:8])}{'...' if len(unknown) > 8 else ''}", grid[h][0].ref))
    # Geography: a column, else a title line above the header ("Market: ...", "Submarket: ...", "Geography: ...").
    geo = None
    for row in grid[:h]:
        for c in row:
            m = re.match(r"\s*(geography|market|submarket|metro|area)\s*[:\-]\s*(.+)", c.text, re.I) if isinstance(c.value, str) else None
            if m:
                geo = (m.group(2).strip(), c.ref)
                break
        if geo:
            break
    rows: list[MarketRow] = []
    in_forecast = False
    p = cols["period"]
    for row in grid[h + 1:]:
        cells = {f: row[j] if j < len(row) else Cell(None, "") for f, j in cols.items()}
        pc = cells["period"]
        nums = {f: c for f, c in cells.items() if f not in ("period", "geography", "forecast") and c.number is not None}
        if pc.is_empty and not nums:
            # A heading line between blocks ("Forecast", "Projected") switches the rows below it.
            texts = " ".join(c.text for c in row if isinstance(c.value, str)).lower()
            if re.search(r"forecast|projected|projection", texts):
                in_forecast = True
            continue
        if not nums:
            if re.search(r"forecast|projected|projection", pc.text.lower()):
                in_forecast = True
            continue
        period = pc.value.strftime("%Y-%m-%d") if hasattr(pc.value, "strftime") else pc.text
        if not _period_ok(period):
            flags.append(Flag("warning", "market", f"Market file: the period '{period or '(blank)'}' can't be read as a date; "
                              "the row is kept as printed.", pc.ref or row[0].ref))
        fc = in_forecast or bool(re.search(r"forecast|proj|\(f\)|\bf$|\*", period.lower()))
        if "forecast" in cells and isinstance(cells["forecast"].value, str):
            fc = bool(re.search(r"forecast|proj", cells["forecast"].text.lower()))
        if geo is None and "geography" in cells and cells["geography"].text:
            geo = (cells["geography"].text, cells["geography"].ref)
        rows.append(MarketRow(period, pc.ref, fc, {f: (c.number, c.ref) for f, c in nums.items()}))
    # Percent columns printed as points (5.2 meaning 5.2%): divide by 100 and say so.
    for f in PCT & set(cols):
        vals = [r.values[f][0] for r in rows if f in r.values]
        if vals and max(abs(v) for v in vals) > 1:
            for r in rows:
                if f in r.values:
                    v, ref = r.values[f]
                    r.values[f] = (v / 100, ref)
            flags.append(Flag("info", "market", f"Market file: '{LABEL[f]}' is printed as percentage points (e.g. {vals[0]:g}), "
                              "so each value was divided by 100.", grid[h][cols[f]].ref))
    if not rows:
        flags.append(Flag("warning", "market", f"Market file {name}: a header row was found but no period rows with numbers under it.",
                          grid[h][p].ref))
    if not geo:
        flags.append(Flag("info", "market", f"Market file {name}: no geography printed (no Market / Submarket / Geography line or column)."))
    return MarketFile(name, geo, printed, rows, flags)
