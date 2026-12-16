"""Draft a fill map from the user's own template, by reading its labels. A draft, never a fill.

Why: mapping a firm's model cell by cell is the one tedious step in template fill. Most models label their
inputs ("Total Units", "Real Estate Taxes", a "Unit # / SF / Market Rent / Lease Rent" header), so a rules pass
can propose most of the map. Every suggestion carries the label it was read from (`why`), and the ones that are
a judgment call (a column with no T-12 / T-3 heading, a block with no visible end) are marked `check`.

Rules, in line with the rest of the tool:
- Only labels and layout are read. No numbers are made up, and nothing is written into the template here.
- A cell that holds a formula is never proposed: that's the model's own logic.
- Columns headed Year 1 / Pro forma / Budget are left alone: those are the user's assumptions, not our history.
- Each key is proposed at most once, and no two proposals share a cell.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .fill import MAP_SHEET_NAME, MapEntry, map_to_csv
from .readers import Cell
from .rentroll import _match_columns

MAX_ROWS, MAX_COLS = 2000, 80
DEFAULT_ROWS = 1000  # a table block with no visible end: a starting point the user is told to check


@dataclass
class Suggestion:
    sheet: str
    cell: str
    key: str
    rows: int | None
    why: str
    check: bool = False  # a judgment call: look before you use it

    @property
    def entry(self) -> MapEntry:
        return MapEntry(self.sheet, self.cell, self.key, self.rows)


def norm(text: str) -> str:
    t = str(text).lower().replace("&", " and ").replace("%", " pct ")
    t = re.sub(r"[^a-z0-9]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


# Plain cells: key -> labels (normalized) that mean it.
SINGLE: dict[str, list[str]] = {
    "property_name": ["property", "property name", "deal name", "deal", "asset name", "project name", "community", "community name"],
    "units": ["units", "total units", "unit count", "number of units", "no of units", "of units", "units total"],
    "rent_roll_as_of": ["rent roll date", "rent roll as of", "rent roll as of date", "as of date"],
    "total_sqft": ["total sf", "total square feet", "rentable sf", "net rentable sf", "net rentable area", "nra", "total rentable sf", "total sq ft"],
    "avg_sqft": ["average sf", "avg sf", "average unit size", "avg unit size", "avg unit sf", "average square feet", "average unit sf"],
    "physical_occupancy": ["occupancy", "physical occupancy", "occupancy pct", "occupied pct", "pct occupied", "physical occupancy pct"],
    "economic_occupancy": ["economic occupancy", "economic occupancy pct"],
    "leased_pct": ["leased pct", "pct leased", "leased"],
    "occupied_units": ["occupied units"],
    "vacant_units": ["vacant units"],
    "avg_market_rent": ["average market rent", "avg market rent", "market rent per unit", "market rent unit", "avg market rent unit"],
    "avg_in_place_rent": ["average in place rent", "avg in place rent", "average rent", "avg rent", "in place rent per unit",
                          "avg lease rent", "average lease rent", "avg in place rent unit"],
    "market_rent_monthly": ["total market rent", "monthly market rent", "market rent monthly"],
    "in_place_rent_monthly": ["total in place rent", "monthly in place rent", "in place rent monthly"],
    "loss_to_lease_pct": ["loss to lease pct", "ltl pct"],
}

# Lines that come in a T-12 and a T-3 annualized flavor: base -> labels. Keys are t12_<base> / t3a_<base>.
PERIOD: dict[str, list[str]] = {
    "gpr": ["gross potential rent", "gpr", "potential rent", "gross market rent", "gross potential rent gpr"],
    "loss_to_lease": ["loss to lease", "gain loss to lease", "loss gain to lease"],
    "vacancy": ["vacancy", "vacancy loss", "physical vacancy"],
    "concessions": ["concessions", "rent concessions"],
    "bad_debt": ["bad debt", "credit loss", "bad debt credit loss"],
    "non_revenue_units": ["non revenue units", "model down units", "employee units", "model units", "non revenue"],
    "other_income": ["other income", "ancillary income", "fee income"],
    "net_rental_income": ["net rental income"],
    "payroll": ["payroll", "salaries and wages", "personnel", "payroll and benefits", "salaries"],
    "repairs": ["repairs and maintenance", "r and m", "repairs", "maintenance", "repairs maintenance"],
    "turnover": ["turnover", "make ready", "turn costs", "turnover make ready"],
    "contract_services": ["contract services", "contracted services"],
    "utilities": ["utilities"],
    "marketing": ["marketing", "advertising", "marketing and advertising", "advertising and marketing"],
    "general_admin": ["general and administrative", "g and a", "administrative", "general administrative", "admin"],
    "management_fee": ["management fee", "management fees", "property management", "property management fee"],
    "taxes": ["real estate taxes", "property taxes", "taxes", "re taxes", "real estate tax"],
    "insurance": ["insurance", "property insurance"],
    "total_income": ["total income", "effective gross income", "egi", "total revenue", "total operating income"],
    "total_opex": ["total expenses", "total operating expenses", "operating expenses", "opex", "total opex"],
    "noi": ["noi", "net operating income"],
}
# Monthly rows (t12m.<key>): the categories plus the three totals. net_rental_income has no monthly key.
MONTHLY = {b: f"t12m.{b}" for b in PERIOD if b != "net_rental_income"}

_T3 = re.compile(r"\b(t ?3|trailing 3|3 mo|3 month|t 3 ann|annualized t ?3)\b")
_T12 = re.compile(r"\b(t ?12|ttm|trailing 12|trailing|historical|actuals?|in ?place|current)\b")
_THEIRS = re.compile(r"\b(year ?\d|yr ?\d|y\d|pro ?forma|budget|underwrit\w*|forecast|projected|stabilized|proposed|uw)\b")
_MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()


def _period(text: str) -> str | None:
    n = norm(text)
    if _THEIRS.search(n):
        return "theirs"
    if _T3.search(n):
        return "t3a"
    if _T12.search(n):
        return "t12"
    return None


def _strip_period(n: str) -> str:
    return re.sub(r"\s+", " ", _T3.sub(" ", _T12.sub(" ", n))).strip()


def _lookup(table: dict[str, list[str]], label: str) -> str | None:
    n = _strip_period(norm(label))
    for cand in (n, re.sub(r"^total ", "", n)):
        for key, names in table.items():
            if cand in names:
                return key
    return None


def _is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def _is_label(v) -> bool:
    return isinstance(v, str) and not v.startswith("=") and bool(re.search(r"[A-Za-z]", v))


def _monthish(v) -> bool:
    if isinstance(v, (date, datetime)):
        return True
    if not isinstance(v, str) or v.startswith("="):
        return False
    n = norm(v)
    return bool(re.fullmatch(r"(%s)[a-z]*( ?\d{2,4})?" % "|".join(_MONTHS), n) or re.fullmatch(r"(month|mo|m|period) ?\d{1,2}", n))


class _Sheet:
    def __init__(self, ws):
        self.name = ws.title
        self.rows, self.styled = [], set()
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, MAX_ROWS), max_col=min(ws.max_column or 1, MAX_COLS)), start=1):
            self.rows.append([c.value for c in row])
            for c, cell in enumerate(row, start=1):
                # An input cell a firm formatted: a number format or a fill (the yellow / blue input convention).
                if cell.has_style and (cell.number_format not in ("General", None) or (cell.fill is not None and cell.fill.fill_type == "solid")):
                    self.styled.add((r, c))
        self.max_row = len(self.rows)

    def v(self, r: int, c: int):
        """1-based row and column."""
        if 1 <= r <= len(self.rows) and 1 <= c <= len(self.rows[r - 1]):
            return self.rows[r - 1][c - 1]
        return None

    def width(self, r: int) -> int:
        return len(self.rows[r - 1]) if 1 <= r <= len(self.rows) else 0


def _ref(c: int, r: int) -> str:
    return f"{get_column_letter(c)}{r}"


def _block_rows(sh: _Sheet, start: int, cols: list[int]) -> tuple[int, str, bool]:
    """How many rows a table block has: down to the row before a total row (a formula or the word Total in the
    block's columns or just left of them). No end in sight = DEFAULT_ROWS, marked check."""
    first = min(cols)
    for r in range(start, sh.max_row + 1):
        vals = [sh.v(r, c) for c in cols]
        left = [sh.v(r, c) for c in range(max(1, first - 2), first)]
        if any(_is_formula(x) for x in vals) or any(isinstance(x, str) and re.match(r"\s*(grand\s+)?totals?\b", x, re.I) for x in vals + left):
            if r == start:
                return DEFAULT_ROWS, "the first row under the headers already holds a formula or a total; check where your data rows are", True
            return r - start, f"rows {start}-{r - 1}, stopping above the total / formula row {r}", False
    if sh.max_row >= start + 9:
        return sh.max_row - start + 1, f"rows {start}-{sh.max_row}, to the last used row; check it's enough for your largest deal", True
    return DEFAULT_ROWS, f"nothing below the headers shows where the block ends, so {DEFAULT_ROWS} rows assumed; change it to fit your template", True


RR_KEYS = {"unit": "rr.unit", "floorplan": "rr.floorplan", "beds": "rr.beds", "baths": "rr.baths", "sqft": "rr.sqft",
           "market_rent": "rr.market_rent", "rent": "rr.rent", "status": "rr.status", "lease_start": "rr.lease_start",
           "lease_end": "rr.lease_end", "move_in": "rr.move_in", "balance": "rr.balance", "concession": "rr.concession",
           "prior_rent": "rr.prior_rent", "subsidy": "rr.subsidy", "finish": "rr.finish", "lease_type": "rr.lease_kind"}


def _rent_roll_table(sh: _Sheet) -> list[Suggestion]:
    for r in range(1, min(sh.max_row, 200) + 1):
        row = [Cell(v if not _is_formula(v) else None, f"{sh.name}!{_ref(i + 1, r)}") for i, v in enumerate(sh.rows[r - 1])]
        row = [Cell(c.value if _is_label(c.value) else None, c.ref) for c in row]
        found = _match_columns(row)
        if "unit" not in found or len({f for f in found if f in ("market_rent", "rent", "sqft", "status", "floorplan", "lease_start", "lease_end")}) < 2:
            continue
        cols = {f: i + 1 for f, i in found.items() if f in RR_KEYS}
        n, end_why, check = _block_rows(sh, r + 1, list(cols.values()))
        return [Suggestion(sh.name, _ref(c, r + 1), RR_KEYS[f], n, f"rent roll header '{sh.v(r, c)}' in row {r}; {end_why}", check)
                for f, c in sorted(cols.items(), key=lambda kv: kv[1])]
    return []


def _month_header(sh: _Sheet, r: int) -> list[int]:
    """Columns of a run of at least 6 month headings in row r (empty list if none)."""
    run: list[int] = []
    best: list[int] = []
    for c in range(1, sh.width(r) + 1):
        if _monthish(sh.v(r, c)):
            run.append(c)
            if len(run) > len(best):
                best = list(run)
        else:
            run = []
    return best if len(best) >= 6 else []


_LINE_HEAD = {"line item", "description", "account name", "gl description", "account description", "line", "line item as in file", "item"}
_ACCT_HEAD = {"account", "acct", "gl", "account number", "acct no", "gl code", "gl account", "account no"}


def _t12_tables(sh: _Sheet) -> tuple[list[Suggestion], set[tuple[int, int]]]:
    """A line-by-line drop (label / category / months) or a category-by-month statement. Returns suggestions and
    the cells they cover, so the plain-label pass leaves those rows alone."""
    out: list[Suggestion] = []
    used: set[tuple[int, int]] = set()
    for r in range(1, min(sh.max_row, 300) + 1):
        months = _month_header(sh, r)
        if not months:
            continue
        heads = {c: norm(sh.v(r, c)) for c in range(1, sh.width(r) + 1) if _is_label(sh.v(r, c)) and c not in months}
        label_col = next((c for c, h in heads.items() if h in _LINE_HEAD and c < months[0]), None)
        cat_col = next((c for c, h in heads.items() if h == "category" or h == "our category"), None)
        if label_col and cat_col:  # a line-by-line drop block
            acct_col = next((c for c, h in heads.items() if h in _ACCT_HEAD), None)
            total_col = next((c for c, h in heads.items() if c > months[-1] and re.fullmatch(r"(total|t ?12|ttm|annual|12 month total)", h)), None)
            cols = [label_col, cat_col] + months[:12] + ([acct_col] if acct_col else [])
            if total_col and not _is_formula(sh.v(r + 1, total_col)):
                cols.append(total_col)
            n, end_why, check = _block_rows(sh, r + 1, cols)
            keyed = [(label_col, "t12.label"), (cat_col, "t12.category")] + ([(acct_col, "t12.account")] if acct_col else [])
            keyed += [(c, f"t12.m{i + 1:02d}") for i, c in enumerate(months[:12])]
            if total_col in cols:
                keyed.append((total_col, "t12.total"))
            for c, key in sorted(keyed):
                out.append(Suggestion(sh.name, _ref(c, r + 1), key, n, f"T-12 line table header '{sh.v(r, c)}' in row {r}; {end_why}", check))
            used |= {(rr, c) for rr in range(r, r + n + 1) for c, _ in keyed}
            continue
        first = months[0]
        if all(isinstance(sh.v(r, c), str) for c in months):
            out.append(Suggestion(sh.name, _ref(first, r), "t12m.months", None,
                                  f"month headings typed as text in row {r}; we write the statement's month names here", True))
        used |= {(r, c) for c in months}
        taken: set[str] = set()
        for rr in range(r + 1, min(sh.max_row, r + 150) + 1):
            if _month_header(sh, rr):
                break
            label = next((sh.v(rr, c) for c in range(first - 1, 0, -1) if _is_label(sh.v(rr, c))), None)
            if not label:
                continue
            base = _lookup(PERIOD, label)
            key = MONTHLY.get(base) if base else None
            used |= {(rr, c) for c in range(1, first)}
            if not key or key in taken:
                continue
            if any(_is_formula(sh.v(rr, c)) for c in months[:12]):
                continue  # the template adds this up itself
            if _period(label) == "theirs":
                continue
            taken.add(key)
            used |= {(rr, c) for c in months}
            out.append(Suggestion(sh.name, _ref(first, rr), key, None, f"row label '{label}' under the month headings in row {r}"))
    return out, used


def _column_period(sh: _Sheet, r: int, c: int) -> str | None:
    """T-12 / T-3 / theirs from the first heading above (r, c), at most 40 rows up."""
    for rr in range(r - 1, max(0, r - 40), -1):
        v = sh.v(rr, c)
        if _is_label(v):
            return _period(v) or "other"
    return None


def _row_cells(sh: _Sheet, r: int, c: int, used: set[tuple[int, int]], text: bool, when: bool) -> tuple[list[int], bool]:
    """Cells right of a label (up to 6) that could take a value, and whether a formula sits among them.
    Stops at the next label."""
    cands, formula = [], False
    for cc in range(c + 1, min(c + 7, MAX_COLS + 1)):
        v = sh.v(r, cc)
        if (r, cc) in used:
            continue
        if _is_formula(v):
            formula = True
            continue
        if v is None or (isinstance(v, (int, float)) and not isinstance(v, bool)) or (when and isinstance(v, (date, datetime))):
            cands.append(cc)
        elif text and isinstance(v, str):
            cands.append(cc)  # last deal's name, to be replaced
            break
        elif _is_label(v):
            break
    return cands, formula


def _strong(sh: _Sheet, r: int, c: int) -> bool:
    """Looks like an input: holds a typed value, or the firm formatted it."""
    v = sh.v(r, c)
    return (r, c) in sh.styled or (v is not None and not _is_formula(v))


def _single_cells(sh: _Sheet, used: set[tuple[int, int]], taken_keys: set[str], taken_cells: set[tuple[str, str]]) -> list[Suggestion]:
    # Pass 1: every label we know, with the cells it could fill.
    found = []
    for r in range(1, sh.max_row + 1):
        for c in range(1, sh.width(r) + 1):
            label = sh.v(r, c)
            if not _is_label(label) or (r, c) in used or len(label) > 60:
                continue
            single = _lookup(SINGLE, label)
            base = None if single else _lookup(PERIOD, label)
            if not single and not base:
                continue
            label_p = _period(label)
            if label_p == "theirs":
                continue
            cands, formula = _row_cells(sh, r, c, used, single == "property_name", single == "rent_roll_as_of")
            found.append((r, c, label, single, base, label_p, cands, formula))
    # The column this sheet keeps its inputs in: where labeled rows already hold a value or an input format.
    votes: dict[int, int] = {}
    for r, c, _l, single, _b, label_p, cands, _f in found:
        if single or label_p:
            for cc in cands:
                if _strong(sh, r, cc):
                    votes[cc] = votes.get(cc, 0) + 1
                    break
    home = max(votes, key=votes.get) if votes else None

    def pick(r: int, cands: list[int]) -> int:
        strong = [cc for cc in cands if _strong(sh, r, cc)]
        if strong:
            return strong[0]
        return home if home in cands else cands[0]

    out = []

    def add(r: int, cc: int, key: str, why: str, check: bool = False) -> None:
        if key in taken_keys or (sh.name, _ref(cc, r)) in taken_cells:
            return
        out.append(Suggestion(sh.name, _ref(cc, r), key, None, why, check))
        taken_keys.add(key)
        taken_cells.add((sh.name, _ref(cc, r)))

    for r, c, label, single, base, label_p, cands, formula in found:
        if not cands:
            continue
        if single or label_p:
            # One value for this label. A formula next to it means the model works it out itself.
            if formula and not any(_strong(sh, r, cc) for cc in cands):
                continue
            key = single or f"{label_p}_{base}"
            add(r, pick(r, cands), key, f"next to the label '{label}' in {_ref(c, r)}")
            continue
        # A line like Payroll in a table of columns: the column headings say T-12, T-3 or the firm's own.
        headed = [(cc, _column_period(sh, r, cc)) for cc in cands]
        hits = [(cc, p) for cc, p in headed if p in ("t12", "t3a")]
        for cc, p in hits:
            name = "T-12" if p == "t12" else "T-3 annualized"
            add(r, cc, f"{p}_{base}", f"label '{label}' in {_ref(c, r)}, column headed {name}")
        if not hits and not formula and not any(p == "theirs" for _, p in headed):
            add(r, pick(r, cands), f"t12_{base}", f"label '{label}' in {_ref(c, r)}; the column has no T-12 heading, so check this is your T-12 (historical) column", True)
    return out


def suggest_map(template: bytes) -> list[Suggestion]:
    """A drafted map for this template. Raises ValueError for a file that isn't an Excel workbook."""
    try:
        wb = load_workbook(io.BytesIO(template), data_only=False)
    except Exception as e:  # noqa: BLE001
        raise ValueError("The template isn't an .xlsx or .xlsm file we can read (an old .xls has to be saved as .xlsx first).") from e
    sheets = [_Sheet(ws) for ws in wb.worksheets if ws.title.strip().lower() != MAP_SHEET_NAME.lower()]
    # Input / assumption sheets first: a label there is more likely the input than the same word on a summary.
    sheets.sort(key=lambda s: 0 if re.search(r"input|assum|drop|data", s.name, re.I) else 1)
    out: list[Suggestion] = []
    rr_done = False
    taken_keys: set[str] = set()
    taken_cells: set[tuple[str, str]] = set()
    used_by: dict[str, set[tuple[int, int]]] = {}
    for sh in sheets:
        used: set[tuple[int, int]] = set()
        if not rr_done:
            rr = _rent_roll_table(sh)
            if rr:
                rr_done = True
                out += rr
                first_row = int(re.sub(r"[A-Z]+", "", rr[0].cell))
                cols = {int(_col(s.cell)) for s in rr}
                used |= {(r, c) for r in range(first_row - 1, first_row + (rr[0].rows or 0)) for c in cols}
        t, tu = _t12_tables(sh)
        t = [s for s in t if s.key not in taken_keys]
        taken_keys |= {s.key for s in t}
        out += t
        used |= tu
        used_by[sh.name] = used
    taken_cells |= {(s.sheet, s.cell) for s in out}
    for sh in sheets:
        out += _single_cells(sh, used_by[sh.name], taken_keys, taken_cells)
    order = {s: i for i, s in enumerate(wb.sheetnames)}
    out.sort(key=lambda s: (order.get(s.sheet, 99), int(re.sub(r"[A-Z]+", "", s.cell)), _col(s.cell)))
    return out


def _col(cell: str) -> int:
    from openpyxl.utils import column_index_from_string

    return column_index_from_string(re.match(r"[A-Z]+", cell).group(0))


def suggestions_csv(sugg: list[Suggestion]) -> str:
    """The draft as a map CSV with a why column (load_fill_map ignores it)."""
    return map_to_csv([s.entry for s in sugg], {i: ("CHECK: " if s.check else "") + s.why for i, s in enumerate(sugg)})
