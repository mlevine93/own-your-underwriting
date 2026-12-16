"""Parse a T-12 (trailing twelve month operating statement) and map it to the standard chart of accounts.

Rules:
- Month columns are found from the header row, never assumed by position.
- Subtotal rows (Total Income, NOI...) are never summed; they are used to tie out.
- Every line keeps the cell references of its numbers.
- A line that can't be mapped goes to an 'Unmapped' bucket inside its section and is flagged,
  so NOI still ties to the file while a human reviews it.
"""

from __future__ import annotations

import copy
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date

from .coa import CATEGORIES, CATEGORY_GROUP, CATEGORY_NAMES, DEDUCTIONS, DEFAULT_MAPPING, Mapping, normalize_label
from .header import find_property_name
from .model import Flag, Metric, Result
from . import scanfix
from .readers import Cell, Grid
from .thresholds import current

MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
_MONTH_TEXT = re.compile(
    r"^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?[\s\-/']*(\d{2}|\d{4})?$"
)
_MONTH_NUM = re.compile(r"^(\d{1,2})[/\-](\d{4}|\d{2})$|^(\d{4})[/\-](\d{1,2})$")
GRAND_INCOME = {
    "total income", "total revenue", "total revenues", "effective gross income", "effective gross revenue",
    "total operating income", "total operating revenue", "egi", "total rental and other income",
}
GRAND_EXPENSE = {"total operating expenses", "total expenses", "total opex", "total operating expense"}
TOTAL_HEADER = ("total", "t12", "t 12", "ttm", "trailing", "12 month", "annual", "ytd")
SUBTOTAL_START = ("total", "net operating income", "noi", "effective gross", "net rental income", "net income", "cash flow", "gross income",
                  "net cash flow", "net cash", "cash flow after")


# A word next to the month that says which kind of column it is: "Jan 2026 Actual", "Jan 2026 Budget", "Var %".
_QUALIFIER = re.compile(
    r"^(?P<pre>(actual|actuals|act|budget|budgeted|bud|bgt|variance|var|var %|% var)\s+)?(?P<month>.*?)"
    r"(?P<post>[\s\-(]+(actual|actuals|act|budget|budgeted|bud|bgt|variance|var|var %|% var|\$ var)\)?)?$"
)
NOT_ACTUAL = ("bud", "bgt", "var")


def _split_qualifier(text: str) -> tuple[str, str | None]:
    """('jan 2026', 'actual' | 'budget' | 'variance' | None) for a header like 'Jan 2026 Budget'."""
    t = text.lower().strip()
    m = _QUALIFIER.match(t)
    if not m or not (m.group("pre") or m.group("post")):
        return t, None
    q = (m.group("pre") or m.group("post")).strip(" -()$")
    kind = "budget" if q.startswith(("bud", "bgt")) else "variance" if "var" in q else "actual"
    return m.group("month").strip(), kind


def _qualifier(cell: Cell) -> str | None:
    return None if isinstance(cell.value, date) else _split_qualifier(cell.text)[1]


def _month_key(cell: Cell) -> tuple[int, int] | None:
    """(year, month) for a month header, or (0, month) when it names a month but no year; None if unreadable."""
    if isinstance(cell.value, date):
        return cell.value.year, cell.value.month
    t = _split_qualifier(cell.text)[0]
    m = _MONTH_TEXT.match(t)
    if m:
        y = m.group(2)
        year = 0 if not y else (int(y) + 2000 if len(y) == 2 else int(y))
        return year, MONTHS.index(m.group(1)[:3]) + 1
    m = _MONTH_NUM.match(t)
    if m:
        if m.group(1):
            mo, y = int(m.group(1)), m.group(2)
        else:
            y, mo = m.group(3), int(m.group(4))
        if 1 <= mo <= 12:
            return (int(y) + 2000 if len(y) == 2 else int(y)), mo
    return None


def _chronological(header: list[Cell], month_cols: list[int]) -> tuple[list[int], str | None]:
    """Month columns in oldest-to-newest order, plus a note when the file had them another way.

    Files that print the newest month first are common; reading them left to right would make the
    'last 3 months' the oldest 3. Months with no year can only be checked when they run backward
    one month at a time."""
    keys = [_month_key(header[i]) for i in month_cols]
    if any(k is None for k in keys):
        return month_cols, None
    if all(k[0] for k in keys):
        ordinals = [k[0] * 12 + k[1] for k in keys]
        if ordinals == sorted(ordinals):
            return month_cols, None
        if len(set(ordinals)) != len(ordinals):
            return month_cols, "warn"
        order = sorted(range(len(month_cols)), key=lambda j: ordinals[j])
        return [month_cols[j] for j in order], ("reversed" if ordinals == sorted(ordinals, reverse=True) else "reordered")
    # No years: newest first shows up as each month being the one before the previous one.
    months = [k[1] for k in keys]
    backward = all((months[j] - months[j + 1]) % 12 == 1 for j in range(len(months) - 1))
    return (month_cols[::-1], "reversed") if backward and len(months) > 1 else (month_cols, None)


def _is_month(cell: Cell) -> bool:
    if isinstance(cell.value, date):
        return True
    t = _split_qualifier(cell.text)[0]
    if not t:
        return False
    return bool(_MONTH_TEXT.match(t) or _MONTH_NUM.match(t))


@dataclass
class LineItem:
    label: str
    account: str
    section: str | None
    category: str | None
    reason: str
    months: list[float]
    total: float
    file_total: float | None
    row_ref: str
    month_refs: list[str] = field(default_factory=list)
    total_ref: str = ""


@dataclass
class T12:
    month_labels: list[str]
    items: list[LineItem]
    categories: list[dict]
    result: Result
    header_ref: str
    printed_totals: dict[str, tuple[float, str]] = field(default_factory=dict)  # "income"/"expense"/"noi" -> (file's own total, cell ref)
    property_name: tuple[str, str] | None = None  # (name as printed, cell ref) from the title rows; None if not printed

    @property
    def n_months(self) -> int:
        return len(self.month_labels)

    @property
    def partial(self) -> bool:
        """Fewer than 12 months (a year-to-date or short statement)."""
        return self.n_months < 12

    @property
    def period(self) -> str:
        """'T-12', or 'T-6' for a six-month statement: what the totals actually cover."""
        return f"T-{self.n_months}"

    @property
    def annual(self) -> str:
        """Label for the yearly figure: 'T-12', or 'T-6 annualized' when it is months x 12/n."""
        return self.period if not self.partial else f"{self.period} annualized"

    @property
    def factor(self) -> float:
        return 12 / self.n_months


# Statements shorter than this aren't read: 1-2 months annualized say almost nothing about a year.
MIN_MONTHS = 3


def _month_gaps(header: list[Cell], month_cols: list[int]) -> list[str]:
    """Months missing between the first and last column (needs years on every header). Empty when consecutive."""
    keys = [_month_key(header[i]) for i in month_cols]
    if any(k is None or not k[0] for k in keys):
        return []
    have = {k[0] * 12 + k[1] - 1 for k in keys}
    lo, hi = min(have), max(have)
    return [f"{MONTHS[o % 12].title()} {o // 12}" for o in range(lo, hi + 1) if o not in have]


def _find_header(grid: Grid) -> tuple[int, list[int], int | None, list[int]] | None:
    """(header row, actual month columns, total column, budget/variance columns left out)."""
    best = None
    for r, row in enumerate(grid[:40]):
        all_months = [i for i, c in enumerate(row) if _is_month(c)]
        # Actual vs budget statements: read the actuals, leave out budget and variance columns.
        skipped = [i for i in all_months if _qualifier(row[i]) in ("budget", "variance")]
        month_cols = [i for i in all_months if i not in skipped]
        if len(month_cols) >= MIN_MONTHS and (best is None or len(month_cols) > len(best[1])):
            total_col = None
            for i, c in enumerate(row):
                if i in all_months:
                    continue
                t = c.text.lower()
                if t and any(t.startswith(w) or w in t for w in TOTAL_HEADER) and not any(w in t for w in NOT_ACTUAL):
                    total_col = i
            best = (r, month_cols, total_col, skipped)
    return best


def _most_month_columns(grid: Grid) -> int:
    return max((sum(_is_month(c) for c in row) for row in grid[:40]), default=0)


def _total_covers_all_months(rows: Grid, month_cols: list[int], total_col: int) -> bool:
    """True when the total column matches the sum of every month column (e.g. a 24-month total)
    on most rows, and not the sum of the last 12."""
    all_hits = last12_hits = 0
    for row in rows:
        if total_col >= len(row) or row[total_col].number is None:
            continue
        vals = [row[i].number or 0.0 for i in month_cols if i < len(row)]
        all_sum, last_sum = sum(vals), sum(vals[-12:])
        if abs(all_sum - last_sum) <= 1.0:
            continue  # this row can't tell the two apart
        tot = row[total_col].number
        all_hits += abs(tot - all_sum) <= 1.0
        last12_hits += abs(tot - last_sum) <= 1.0
    return all_hits > 0 and all_hits > last12_hits


def _label_col(grid: Grid, start: int, first_month: int) -> tuple[int, int | None]:
    """Pick the column left of the months with the most text (labels); a column of mostly codes is the account column."""
    text_counts: dict[int, int] = {}
    code_counts: dict[int, int] = {}
    for row in grid[start : start + 200]:
        for i in range(min(first_month, len(row))):
            c = row[i]
            if isinstance(c.value, str) and re.search(r"[a-zA-Z]{3,}", c.value):
                text_counts[i] = text_counts.get(i, 0) + 1
            elif c.number is not None or (isinstance(c.value, str) and re.match(r"^[\d\-\.]+$", c.value)):
                code_counts[i] = code_counts.get(i, 0) + 1
    if not text_counts:
        raise ValueError("Couldn't find a column of line item names to the left of the month columns.")
    label = max(text_counts, key=lambda i: text_counts[i])
    account = max(code_counts, key=lambda i: code_counts[i]) if code_counts else None
    return label, account


def _section_from_header(label: str) -> str | None:
    n = normalize_label(label)
    if any(w in n for w in ("capital", "non operating", "nonoperating", "below the line", "debt service", "other expenses below")):
        return "below_line"
    if "expense" in n or n in ("expenses", "operating expenses", "opex"):
        return "expense"
    if "income" in n or "revenue" in n or n in ("rental", "revenues"):
        return "income"
    return None


def _loss_checks(items: list, n_mo: int, P: str, th, flags: list[Flag]) -> None:
    """Bad debt and vacancy + collection loss as a share of GPR, against the thresholds in oyu/thresholds.py."""
    def tot(cat: str, last3: bool = False) -> tuple[float, int]:
        its = [i for i in items if i.category == cat]
        return sum(sum(i.months[-3:]) if last3 else i.total for i in its), len(its)
    gpr, n_gpr = tot("gpr")
    if not n_gpr or gpr <= 0:
        return
    bad, n_bad = tot("bad_debt")
    warn = th["t12_bad_debt_warn_share"]
    if warn is not None and n_bad:
        gpr3, _ = tot("gpr", last3=True)
        bad3, _ = tot("bad_debt", last3=True)
        for label, b, g in ((P, bad, gpr), ("T-3", bad3, gpr3)):
            if label == "T-3" and n_mo <= 3:
                continue
            share = abs(b) / g if g > 0 else None
            if share is not None and round(share, 6) > warn:
                flags.append(Flag("warning", "t12", f"Bad debt ({label}) is {share:.1%} of GPR, over your {warn:.1%} line (t12_bad_debt_warn_share). "
                                  "Check delinquency and write-off timing before you underwrite collections."))
    floor = th["agency_min_vacancy_collection_loss"]
    vac, n_vac = tot("vacancy")
    if floor is not None and n_vac:
        share = abs(vac + bad) / gpr
        if round(share, 6) < floor:
            what = "vacancy and bad debt" if n_bad else "vacancy (no bad debt line)"
            flags.append(Flag("info", "t12", f"{P} {what} come to {share:.1%} of GPR. Agency lenders underwrite at least {floor:.0%} vacancy and collection loss "
                              f"(Freddie Mac Guide 17.2(k)), so a lender's NOI will likely be lower than this statement's. Concessions and non-revenue units "
                              "are not counted here."))


def parse_t12(grid: Grid, units: int | None = None, mapping: Mapping | None = None) -> T12:
    mapping = mapping or DEFAULT_MAPPING
    result = Result()
    flags = result.flags
    found = _find_header(grid)
    if not found:
        n = _most_month_columns(grid)
        if 0 < n < MIN_MONTHS:
            raise ValueError(f"Found only {n} month column(s). This reads operating statements with at least {MIN_MONTHS} months "
                             "(12 for a true T-12); fewer months say too little about a year to annualize. Export more months if the property has them.")
        raise ValueError("Couldn't find the month columns in the T-12 header row (e.g. Jan 2026 ... Dec 2026).")
    h_idx, month_cols, total_col, skipped_cols = found
    # Totals tie within $1 (exports round), or to the cent for a scan, where a $1 gap is a misread digit (oyu/ocr.py).
    tie_tol = getattr(grid, "tie_tolerance", 1.0)
    header = grid[h_idx]
    if skipped_cols:
        flags.append(Flag("info", "t12", f"Actual and budget/variance columns side by side: read the {len(month_cols)} actual month columns and left out {len(skipped_cols)} budget/variance column(s) (e.g. '{header[skipped_cols[0]].text}').", header[skipped_cols[0]].ref))
    month_cols, order_note = _chronological(header, month_cols)
    if order_note in ("reversed", "reordered"):
        how = "newest month first" if order_note == "reversed" else "out of date order"
        flags.append(Flag("info", "t12", f"The month columns run {how} ({header[month_cols[-1]].text} ... {header[month_cols[0]].text} as printed); read oldest to newest, so T-3 is {', '.join(header[i].text for i in month_cols[-3:])}.", header[month_cols[0]].ref))
    elif order_note == "warn":
        flags.append(Flag("warning", "t12", "The same month appears in more than one column; the trailing 12 months and T-3 may be wrong. Check the header row.", header[month_cols[0]].ref))
    if len(month_cols) > 12:
        flags.append(Flag("info", "t12", f"Found {len(month_cols)} month columns; using the last 12 as the trailing twelve months."))
        if total_col is not None and _total_covers_all_months(grid[h_idx + 1 :], month_cols, total_col):
            flags.append(Flag("info", "t12", f"The '{header[total_col].text}' column is the total of all {len(month_cols)} months, not the trailing 12, so it isn't used. Totals are the sum of the last 12 months.", header[total_col].ref))
            total_col = None
        month_cols = month_cols[-12:]
    month_labels = [header[i].text for i in month_cols]
    n_mo = len(month_cols)
    period = f"T-{n_mo}"
    annual = "T-12" if n_mo == 12 else f"{period} annualized"
    factor = 12 / n_mo
    gaps = _month_gaps(header, month_cols)
    if gaps:
        flags.append(Flag("warning", "t12", f"The month columns skip {', '.join(gaps[:3])}{' and more' if len(gaps) > 3 else ''}: "
                          f"{month_labels[0]} to {month_labels[-1]} isn't {n_mo} months in a row. Check the export before relying on the totals.", header[month_cols[0]].ref))
    if n_mo < 12:
        flags.append(Flag("warning", "t12", f"This is a {n_mo}-month statement ({month_labels[0]} to {month_labels[-1]}), not a full T-12. "
                          f"Totals are labeled {period}; the yearly figures are {period} x 12/{n_mo} ('{annual}'). Seasonal lines (utilities, snow, "
                          "turnover, taxes and insurance paid in lumps) can make that wrong. Get the full 12 months before relying on it.", header[month_cols[0]].ref))
    label_col, account_col = _label_col(grid, h_idx + 1, month_cols[0])
    if getattr(grid, "scanned", False) and total_col is not None:
        # A scan: fix misread cells only where the report's own totals prove the value (oyu/scanfix.py), on a copy.
        grid = copy.copy(grid)
        grid[:] = [list(row) for row in grid]
        fixed = scanfix.repair_t12(grid, h_idx + 1, month_cols, total_col, label_col, SUBTOTAL_START)
        for label, fixes in fixed:
            flags.append(Flag("warning", "t12", scanfix.describe(label, fixes), fixes[0].ref))
        if fixed:
            n = sum(len(f) for _, f in fixed)
            flags.append(Flag("info", "t12", f"Scan clean-up: {n} misread number(s) on {len(fixed)} line(s) were corrected from the report's own "
                              "totals (each listed). Anything the totals can't prove was left as read and stays flagged."))

    items: list[LineItem] = []
    section: str | None = None
    less_block = False  # inside a "Less: ..." heading, where losses may be printed as positive numbers
    file_tot: dict[str, tuple[float, str]] = {}
    # Files without section headers: lines above the first grand income row are income.
    grand_income_row = None
    for r_i, row in enumerate(grid[h_idx + 1 :], start=h_idx + 1):
        if label_col < len(row) and normalize_label(row[label_col].text) in GRAND_INCOME:
            grand_income_row = r_i
            break
    implied_flagged = False
    below_noi = False  # set once the file's NOI row is passed
    noi_label: tuple[str, str] | None = None

    def row_total(row: list[Cell]) -> tuple[float | None, str]:
        if total_col is not None and total_col < len(row) and row[total_col].number is not None:
            return row[total_col].number, row[total_col].ref
        vals = [row[i].number for i in month_cols if i < len(row) and row[i].number is not None]
        return (sum(vals), "") if vals else (None, "")

    for r_i, row in enumerate(grid[h_idx + 1 :], start=h_idx + 1):
        if label_col >= len(row):
            continue
        label = row[label_col].text
        if not label:
            continue
        nums = [row[i] for i in month_cols if i < len(row) and row[i].number is not None]
        n = normalize_label(label)
        value_cols = month_cols + ([total_col] if total_col is not None else [])
        unreadable = [
            row[i] for i in value_cols
            if i < len(row) and isinstance(row[i].value, str) and re.search(r"\d", row[i].value) and not _is_month(row[i])
        ]
        if unreadable:
            flags.append(Flag("error", "t12", f"'{label}': {len(unreadable)} value(s) couldn't be read as numbers (e.g. '{unreadable[0].text}'); they count as 0, so check this line.", unreadable[0].ref))
        if not nums and (total_col is None or total_col >= len(row) or row[total_col].number is None):
            s = _section_from_header(label)
            if s and not below_noi:
                section = s
            less_block = n.startswith("less")
            continue
        if n.startswith(SUBTOTAL_START) or "net operating income" in n:
            tot, ref = row_total(row)
            if tot is not None:
                if "net operating income" in n or n == "noi":
                    file_tot["noi"] = (tot, ref or row[label_col].ref)
                elif n in GRAND_EXPENSE:
                    file_tot["expense"] = (tot, ref or row[label_col].ref)
                elif n in GRAND_INCOME:
                    file_tot["income"] = (tot, ref or row[label_col].ref)
            if n in GRAND_INCOME and section in (None, "income"):
                section = "expense"  # a grand income total usually ends the income section
            if ("net operating income" in n or n == "noi") and tot is not None and not below_noi:
                # Everything printed under NOI (capex, debt service, owner items) is below NOI, header or not.
                below_noi = True
                section = "below_line"
                noi_label = (row[label_col].text, row[label_col].ref)
            continue

        months = []
        refs = []
        for i in month_cols:
            c = row[i] if i < len(row) else None
            months.append(c.number if c is not None and c.number is not None else 0.0)
            refs.append(c.ref if c is not None else "")
        computed = sum(months)
        file_total = row[total_col].number if total_col is not None and total_col < len(row) else None
        total_ref = row[total_col].ref if total_col is not None and total_col < len(row) else ""
        if file_total is not None and abs(file_total - computed) > tie_tol:
            flags.append(Flag("error", "t12", f"'{label}': {n_mo} months sum to {computed:,.2f} but the file's total says {file_total:,.2f}. Using the sum of months.", total_ref))

        line_section = section
        if section is None and grand_income_row is not None and r_i < grand_income_row:
            line_section = "income"
            if not implied_flagged:
                flags.append(Flag("info", "t12", f"No section headers: lines above '{grid[grand_income_row][label_col].text}' are treated as income, lines below it as expenses.", grid[grand_income_row][label_col].ref))
                implied_flagged = True
        account = row[account_col].text if account_col is not None and account_col < len(row) else ""
        category, reason = mapping.classify(label, line_section, account)
        if below_noi and category != "below_line" and noi_label:
            flags.append(Flag("warning", "t12", f"'{label}' is printed below the file's NOI row ('{noi_label[0]}', {noi_label[1]}) but your mapping puts it in {CATEGORY_NAMES.get(category or '', 'no category')}. Check it belongs in NOI.", row[label_col].ref))
        elif below_noi and noi_label and "below-NOI keyword" not in reason:
            reason = f"printed below the file's NOI row ({noi_label[1]})"
        if line_section != section:
            reason += " (above the total income row)"
        if less_block and category in DEDUCTIONS and computed > 0:
            months = [-v for v in months]
            computed = -computed
            file_total = -file_total if file_total is not None else None
            reason += "; shown as positive under a 'Less:' heading, so subtracted"
            flags.append(Flag("info", "t12", f"'{label}' is printed as a positive number under a 'Less:' heading; treated as a deduction ({computed:,.2f}).", row[label_col].ref))
        if category is None:
            flags.append(Flag("error", "t12", f"'{label}' couldn't be mapped ({reason}); excluded from NOI until mapped.", row[label_col].ref))
        elif category.startswith("unmapped"):
            flags.append(Flag("warning", "t12", f"'{label}' didn't match any rule; counted in {CATEGORY_NAMES[category]} so NOI still ties. Map it on the review screen or in a mapping file (oyu --export-mapping).", row[label_col].ref))

        if category == "one_time":
            side = {"income": "income", "expense": "expense"}.get(line_section or "")
            if side:
                flags.append(Flag("warning", "t12", f"'{label}' ({computed:,.0f}) is set aside as one-time: it stays in the tie-out to the file's own "
                                  f"{'total income' if side == 'income' else 'total expenses'}, but it's left out of NOI and everything built on it. "
                                  "Make sure it really won't recur.", row[label_col].ref))
            else:
                flags.append(Flag("warning", "t12", f"'{label}' is set aside as one-time, but the file doesn't say whether it's income or an expense, "
                                  "so the tie-out to the file's totals leaves it out. Check the tie-out.", row[label_col].ref))

        items.append(LineItem(label, account, line_section, category, reason, months, computed, file_total, row[label_col].ref, refs, total_ref))

    if not items:
        raise ValueError("Found the month header but no line items under it.")

    # Category roll-up
    cats: list[dict] = []
    by_cat: dict[str, list[LineItem]] = {}
    for it in items:
        if it.category:
            by_cat.setdefault(it.category, []).append(it)

    def t3(its: list[LineItem]) -> float:
        return sum(sum(i.months[-3:]) for i in its) * 4

    income_t12 = sum(i.total for i in items if i.category and CATEGORY_GROUP[i.category] == "income")
    expense_t12 = sum(i.total for i in items if i.category and CATEGORY_GROUP[i.category] == "expense")
    P = period
    income_t3 = t3([i for i in items if i.category and CATEGORY_GROUP[i.category] == "income"])
    expense_t3 = t3([i for i in items if i.category and CATEGORY_GROUP[i.category] == "expense"])
    for key, name, group in CATEGORIES:
        its = by_cat.get(key, [])
        if not its:
            continue
        total = sum(i.total for i in its)
        row = {
            "Category": name,
            "Group": group,
            "Line items": len(its),
            P: total,
            **({annual: total * factor} if n_mo != 12 else {}),
            "T-3 annualized": t3(its),
            f"% of income ({P})": (total / income_t12) if income_t12 else None,
        }
        if units:
            row[f"Per unit ({annual})"] = total * factor / units
        cats.append(row)
        if key in DEDUCTIONS and total > 0:
            flags.append(Flag("warning", "t12", f"{name} totals +{total:,.0f}. Losses are usually negative on a T-12; check whether the file subtracts it elsewhere."))
        if group == "expense" and total < 0:
            flags.append(Flag("warning", "t12", f"{name} totals {total:,.0f} (negative). Check for credits or a sign flip."))

    # T-3 annualized multiplies the last 3 months by 4. A bill paid in lumps (taxes, insurance) or a
    # one-off makes that wrong for its line, so say which lines swing far from their 12-month pace.
    th = current()  # oyu/thresholds.py: every number below is a default you can change
    swing = th["t12_t3_swing_share"]
    floor = max(th["t12_t3_swing_floor_dollars"], th["t12_t3_swing_floor_income_share"] * abs(income_t12))
    for it in items:
        if not it.category or CATEGORY_GROUP[it.category] not in ("income", "expense") or not it.total:
            continue
        if n_mo <= 3:
            break  # T-3 annualized is the whole statement; nothing to compare
        t3_line = sum(it.months[-3:]) * 4
        pace = it.total * factor
        if abs(t3_line - pace) > max(swing * abs(pace), floor):
            whole = f"the 12 months total {pace:,.0f}" if n_mo == 12 else f"the {n_mo} months annualize to {pace:,.0f}"
            flags.append(Flag("warning", "t12", f"'{it.label}': last 3 months x 4 = {t3_line:,.0f}, but {whole}. Paid unevenly or a one-off? Check before relying on T-3 annualized for this line.", it.row_ref))

    # A flat line (taxes, a contract) that's the same every month but one or two: a true-up, credit or one-off the
    # 12-month total carries. Facts only (which month, how far off); the number itself is never changed.
    odd_share = th["t12_odd_month_share"]
    if odd_share is not None and n_mo >= 6:
        for it in items:
            if not it.category or CATEGORY_GROUP[it.category] not in ("income", "expense") or not it.total:
                continue
            vals = [round(v or 0.0, 2) for v in it.months]
            usual, count = Counter(vals).most_common(1)[0]
            odd = [i for i, v in enumerate(vals) if v != usual]
            if usual == 0 or count < n_mo - 2 or not odd:
                continue
            big = [i for i in odd if abs(vals[i] - usual) > max(odd_share * abs(usual), th["t12_t3_swing_floor_dollars"])]
            if not big:
                continue
            what = "; ".join(f"{month_labels[i]} is {vals[i]:,.0f} ({vals[i] - usual:+,.0f})" for i in big)
            flags.append(Flag("warning", "t12", f"'{it.label}' is {usual:,.0f} in {count} of {n_mo} months, but {what}. "
                              "A true-up, credit or one-off? Normalize it before underwriting this line.", it.row_ref))

    _loss_checks(items, n_mo, P, th, flags)

    noi_t12 = income_t12 - expense_t12
    noi_t3 = income_t3 - expense_t3
    # One-time lines the user set aside: out of NOI, but still part of the file's own printed totals.
    ot_inc = sum(i.total for i in items if i.category == "one_time" and i.section == "income")
    ot_exp = sum(i.total for i in items if i.category == "one_time" and i.section == "expense")
    n_ot = sum(1 for i in items if i.category == "one_time")
    item_span = f"{len(items)} line items, {items[0].row_ref} to {items[-1].row_ref}"
    m = result.metrics
    nri = [i for i in items if i.category == "gpr" or i.category in DEDUCTIONS]
    ann_note = "" if n_mo == 12 else f"; {n_mo} months only"
    nri_total = sum(i.total for i in nri)
    has_gpr = any(i.category == "gpr" for i in items)
    if has_gpr:
        m.append(Metric(f"Net rental income ({P})", nri_total, "Gross potential rent less loss-to-lease, vacancy, concessions, bad debt and non-revenue units" + ann_note))
        if n_mo != 12:
            m.append(Metric(f"Net rental income ({annual})", nri_total * factor, f"{P} x 12/{n_mo}"))
        if n_mo != 3:
            m.append(Metric("Net rental income (T-3 annualized)", t3(nri), "Same lines, last 3 months x 4"))
    m.append(Metric(f"Total income ({P})", income_t12, f"Sum of income-category lines (effective gross income); {item_span}{ann_note}"))
    m.append(Metric(f"Total operating expenses ({P})", expense_t12, "Sum of expense-category lines (excludes below-NOI items)" + ann_note))
    m.append(Metric(f"NOI ({P})", noi_t12, "Total income - total operating expenses" + ann_note))
    m.append(Metric(f"Expense ratio ({P})", expense_t12 / income_t12 if income_t12 else None, "Operating expenses / total income"))
    if n_mo != 12:
        how = f"{P} x 12/{n_mo} ({month_labels[0]} to {month_labels[-1]}); not a full year, so seasonal lines can make it wrong"
        m.append(Metric(f"Total income ({annual})", income_t12 * factor, how))
        m.append(Metric(f"Total operating expenses ({annual})", expense_t12 * factor, how))
        m.append(Metric(f"NOI ({annual})", noi_t12 * factor, how))
    if n_mo != 3:  # a 3-month statement's annualized figures already are T-3 annualized
        m.append(Metric("Total income (T-3 annualized)", income_t3, f"Last 3 months ({', '.join(month_labels[-3:])}) x 4"))
        m.append(Metric("Total operating expenses (T-3 annualized)", expense_t3, "Last 3 months x 4"))
        m.append(Metric("NOI (T-3 annualized)", noi_t3, "T-3 income - T-3 expenses"))
    if units:
        m.append(Metric(f"NOI per unit ({annual})", noi_t12 * factor / units, f"NOI ({annual}) / {units} units from the rent roll"))
        m.append(Metric(f"Operating expenses per unit ({annual})", expense_t12 * factor / units, f"Operating expenses ({annual}) / {units} units"))
    if n_ot:
        m.append(Metric(f"One-time income set aside ({P})", ot_inc, "Income lines you marked one-time; in the file's total income, not in NOI" + ann_note))
        m.append(Metric(f"One-time expenses set aside ({P})", ot_exp, "Expense lines you marked one-time; in the file's total expenses, not in NOI" + ann_note))
    below = sum(i.total for i in items if i.category == "below_line")
    if below:
        m.append(Metric(f"Below-NOI items ({P})", below, "Capex, reserves, debt service and non-operating lines; not in NOI" + ann_note))

    with_ot = f", counting the {n_ot} one-time line(s) you set aside" if n_ot else ""
    for key, label, computed in (("income", "Total income", income_t12 + ot_inc), ("expense", "Total operating expenses", expense_t12 + ot_exp),
                                 ("noi", "NOI", noi_t12 + ot_inc - ot_exp)):
        if key in file_tot:
            ft, ref = file_tot[key]
            if abs(ft - computed) > tie_tol:
                flags.append(Flag("error", "t12", f"{label} doesn't tie: file says {ft:,.2f}, mapped lines sum to {computed:,.2f}{with_ot} (difference {computed - ft:,.2f}).", ref))
            else:
                flags.append(Flag("info", "t12", f"{label} ties to the file's own total ({ft:,.2f}){with_ot}.", ref))
    if "noi" not in file_tot:
        flags.append(Flag("info", "t12", "The file has no NOI row to tie out against."))

    return T12(month_labels, items, cats, result, header[month_cols[0]].ref, file_tot, find_property_name(grid, h_idx))
