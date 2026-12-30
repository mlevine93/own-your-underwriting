"""Parse a multifamily rent roll (one row per unit) and summarize it.

Rules: find columns by header name, never by position. Anything the parser
can't read with confidence becomes a Flag instead of a guess.
"""

from __future__ import annotations

from collections.abc import Iterable

import difflib
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime

from . import scanfix
from .header import find_property_name
from .model import Flag, Metric, Result
from .coa import DEFAULT_MAPPING, UNIT_STATUSES, Mapping, normalize_label
from .readers import Cell, Grid, excel_serial_date, parse_date
from .thresholds import current

# Field -> header names. Exact matches win over "contains" matches.
FIELDS: dict[str, list[str]] = {
    "unit": ["unit", "unit #", "unit no", "unit number", "unit id", "apt", "apartment", "apt #", "bldg unit"],
    # Garden deals number units per building (Bldg 1 #101 and Bldg 2 #101), so the building is part of the unit's key.
    "building": ["building", "bldg", "bldg #", "building #", "building number", "building no", "bldg no", "bldg id", "building id"],
    "floorplan": ["floorplan", "floor plan", "unit type", "plan", "type", "bed bath", "bd ba", "unit style"],
    "sqft": ["sqft", "sq ft", "sf", "square feet", "rentable sf", "unit sf", "area", "size"],
    "market_rent": ["market rent", "market", "asking rent", "potential rent", "gross potential rent"],
    "rent": [
        "lease rent", "actual rent", "in place rent", "in-place rent", "contract rent", "current rent",
        "effective rent", "charged rent", "rent amount", "monthly rent", "rent",
    ],
    "status": ["status", "unit status", "occupancy status", "lease status", "occupancy"],
    "tenant": ["tenant", "resident", "resident name", "tenant name", "lessee", "name"],
    "lease_start": ["lease start", "lease from", "lease begin", "start date", "move in", "move in date"],
    "lease_end": ["lease end", "lease to", "lease expiration", "lease exp", "expiration", "expiration date", "end date"],
    # Multi-line charge rent rolls: one row per lease charge (rent, pet, parking...).
    # What the resident owes (or has prepaid) on the rent roll's date. Never a deposit column (see _match_columns).
    "balance": ["balance", "current balance", "balance due", "amount due", "total balance", "outstanding balance", "ar balance",
                "rent balance", "resident balance", "past due", "delinquent", "delinquency", "receivable", "receivables"],
    # Recurring monthly concession per unit, as the rent roll prints it. Exact header matches only (see _match_columns),
    # so "Concession End Date" or "Concession Type" is never read as a dollar column.
    "concession": [
        "concession", "concessions", "concession amount", "concession amt", "monthly concession", "monthly concessions",
        "recurring concession", "recurring concessions", "rent concession", "rent concessions", "concession monthly",
        "concession per month", "discount", "rent discount", "monthly discount", "recurring discount", "concession discount",
    ],
    # Bedroom / bathroom count columns. Exact header matches only, so "BD/BA" stays a floorplan column and
    # "Bath Fee" is never read as a bathroom count.
    "beds": ["beds", "bedrooms", "bedroom", "bed", "br", "bd", "# beds", "# bedrooms", "no of bedrooms", "bedroom count"],
    "baths": ["baths", "bathrooms", "bathroom", "bath", "ba", "# baths", "# bathrooms", "no of bathrooms", "bathroom count"],
    # Trade-out inputs. Exact header matches only: a "Prior Balance" or "Move In Special" column is never read as these.
    "prior_rent": ["prior rent", "previous rent", "prior lease rent", "previous lease rent", "old rent", "prior rate",
                   "previous rate", "prior effective rent", "last rent", "expiring rent", "prior market rent paid"],
    "move_in": ["move in", "move in date", "movein", "move in dt", "moved in", "mi date", "original move in"],
    "lease_type": ["lease type", "new renewal", "new or renewal", "lease kind", "new lease renewal", "lease status type"],
    # Renovated vs classic interiors. Exact header matches only, so "Renovation Date" or "Upgrade Fee" is never read as it.
    "finish": ["renovated", "reno", "renovation", "renovation status", "reno status", "interior", "interior finish", "finish",
               "finish level", "unit finish", "upgrade", "upgraded", "upgrade status", "scheme", "classic renovated"],
    "charge_code": ["charge code", "charge", "code", "charge type", "transaction code"],
    "charge_amount": ["amount", "charge amount", "charges"],
    # Affordable / subsidy program column. Exact header matches only (see _match_columns), so "Rent Type"
    # is never read as a rent or floorplan column when it's here.
    "subsidy": [
        "subsidy", "subsidy type", "subsidy program", "subsidized", "program", "housing program", "affordable",
        "affordability", "affordable program", "set aside", "set-aside", "ami", "ami %", "ami level", "% ami",
        "income limit", "income level", "rent type", "voucher", "voucher type", "hap", "hap amount",
        "subsidy amount", "lihtc", "section 8", "restriction", "rent restriction",
    ],
}
# Resolve the specific fields before the generic ones ("market rent" before "rent").
FIELD_ORDER = ["unit", "building", "subsidy", "balance", "concession", "beds", "baths", "prior_rent", "market_rent", "rent", "floorplan", "sqft", "status", "tenant", "lease_start", "lease_end", "move_in", "lease_type", "finish", "charge_code", "charge_amount"]
# Charge codes that count as base rent in a multi-line charge rent roll. Anything else is "other charges".
RENT_CHARGE_CODES = {"rent", "rnt", "base rent", "baserent", "rent charge", "apt rent", "apartment rent", "residential rent", "resrent", "res rent"}
# Charge codes for concessions in a multi-line charge rent roll: whole words or phrases in the code. They lower
# effective rent; they are not rent and not other charges.
CONCESSION_CODE_WORDS = ("concession", "concessions", "concess", "conc", "special", "specials", "discount", "free rent",
                         "rent credit", "promo", "promotion", "move in special", "look and lease")


def is_concession_code(code: str) -> bool:
    padded = f" {_norm(code)} "
    return any(f" {w} " in padded for w in CONCESSION_CODE_WORDS)


def charge_kind(code: str, known: dict[str, str] | None = None) -> str:
    """rent, subsidy (rent a housing program pays), concession or other. `known` = charge codes from the mapping file."""
    if known and normalize_label(code) in known:
        return known[normalize_label(code)]
    n = _norm(code)
    return "rent" if n in RENT_CHARGE_CODES else "subsidy" if n in SUBSIDY_CHARGE_CODES else "concession" if is_concession_code(code) else "other"


# Subsidy / affordable programs, matched as whole words or phrases in a subsidy column, a status, or a charge code.
# Plain rules, no guessing: a label that matches none of these and none of MARKET_RATE_WORDS gets a warning flag.
SUBSIDY_WORDS = (
    "section 8", "sec 8", "sec8", "s8", "hcv", "housing choice", "voucher", "vouchers", "hap", "lihtc", "tax credit",
    "affordable", "ami", "bmr", "below market", "income restricted", "rent restricted", "restricted", "subsidized",
    "subsidised", "subsidy", "pbv", "pbra", "project based", "hud", "public housing", "vash", "inclusionary", "set aside",
)
MARKET_RATE_WORDS = ("market", "market rate", "mkt", "conventional", "unrestricted", "none", "no", "n a", "na", "standard", "0")
# Charge codes for rent paid by a housing program (HAP). They are rent, so they count toward in-place rent.
SUBSIDY_CHARGE_CODES = {"hap", "hap rent", "hap payment", "subsidy", "subsidy rent", "hcv", "s8", "sec8", "sec 8",
                        "section 8", "voucher", "hud", "hud rent", "hud subsidy", "housing assistance"}
FUTURE_WORDS = ("future", "applicant", "pending move in")
MTM_WORDS = ("mtm", "month to month", "m t m", "mo to mo", "m m")

OCCUPIED_WORDS = ("occupied", "occ", "current", "notice", "ntv", "eviction", "leased", "o")
VACANT_WORDS = ("vacant", "vac", "v", "unrented", "available", "empty", "unoccupied")
NON_REVENUE_WORDS = ("model", "down", "admin", "office", "employee", "staff", "non revenue", "non-revenue",
                     "offline", "rehab", "renovation")
# A unit being turned for the next resident is a vacant revenue unit, not a down unit.
VACANT_PHRASES = ("make ready", "not ready")
# A status that starts by denying occupancy ("Not Occupied", "Non-Occupied", "Not Leased") is vacant.
NEGATED_STATUS = re.compile(r"^(not|non) ?(occupied|occ|leased|rented)\b")
# A pre-leased unit is still empty: the new resident hasn't moved in.
PRELEASED = ("pre leased", "preleased", "pre lease", "prelease")
# One-letter status codes, read only when the whole status is that letter.
STATUS_CODES = {"o": "occupied", "c": "occupied", "v": "vacant", "m": "non_revenue", "d": "non_revenue", "e": "non_revenue"}
# A recap cell with its number inline ("Total Units: 48", "Market Rent: $3,000"); never a header label.
RECAP_CELL = re.compile(r":\s*\$?\s*\d")
PROPERTY_TOTAL_LABELS = ("total", "totals", "grand total", "property total", "report total")
# Printed totals the parser compares its own sums against (labels as normalized by _norm).
PRINTED_LABELS = {
    "units": ("units", "total units", "unit count", "number of units", "# of units", "total unit count"),
    "occupied": ("occupied", "occupied units", "total occupied"),
    "vacant": ("vacant", "vacant units", "total vacant"),
    "market_rent": ("market rent", "total market rent", "total market", "total asking rent", "asking rent"),
    "rent": ("total rent", "total actual rent", "total in place rent", "total lease rent", "total scheduled rent",
             "total contract rent", "actual rent", "scheduled rent", "contract rent", "in place rent"),
}
NUMBER_LABELS = {"sqft": "sq ft", "market_rent": "market rent", "rent": "in-place rent", "concession": "concession", "prior_rent": "prior rent"}
TOTAL_WORDS = ("total", "summary", "average", "grand total", "subtotal")


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9#&/ -]", " ", text.lower()).replace("-", " ").replace("/", " ")).strip()


def _subsidy_word(text: str) -> str | None:
    """The first subsidy word or phrase in the text, matched as whole words ("Section 8" yes, "Hapgood" no)."""
    padded = f" {_norm(text)} "
    return next((w for w in SUBSIDY_WORDS if f" {w} " in padded), None)


def _read_subsidy_cell(cell: Cell) -> str:
    """'subsidized', 'market', 'blank' or 'unknown' for one cell of a subsidy column.
    A positive number (a HAP amount, an AMI percent) means subsidized; zero or blank means not."""
    if cell.is_empty:
        return "blank"
    if not isinstance(cell.value, str):
        n = cell.number
        if n is None:
            return "unknown"
        return "subsidized" if n > 0 else "market"
    if _subsidy_word(cell.text):
        return "subsidized"
    t = _norm(cell.text)
    if not t or t in MARKET_RATE_WORDS:
        return "market" if t else "blank"
    if re.fullmatch(r"\d+(\.\d+)?", t) or re.fullmatch(r"\$?[\d,]+(\.\d+)?%?", cell.text.strip()):
        return "subsidized" if float(re.sub(r"[^\d.]", "", cell.text) or 0) > 0 else "market"  # "60%" in an AMI column
    return "unknown"


@dataclass
class Unit:
    unit: str
    floorplan: str
    sqft: float | None
    market_rent: float | None
    rent: float | None
    status: str  # occupied | vacant | non_revenue | unknown
    raw_status: str
    tenant: str
    lease_start: date | None
    lease_end: date | None
    row_ref: str
    refs: dict[str, str] = field(default_factory=dict)  # field -> cell ref
    month_to_month: bool = False  # lease end cell says MTM / month-to-month
    charges: list[tuple[str, float, str]] = field(default_factory=list)  # (code, amount, cell ref), multi-line formats
    subsidy: str = ""  # affordable / subsidy program as the file shows it ("" = market rate or not stated)
    subsidy_ref: str = ""  # cell the subsidy was read from
    lease_state: str = ""  # "Notice", "Notice, re-leased", "Pre-leased", "Eviction" or "" (from the status words)
    balance: float | None = None  # what the resident owes (+) or has prepaid (-), as printed
    balance_ref: str = ""
    concession: float | None = None  # recurring monthly concession, as a positive discount off rent (sign as printed ignored)
    concession_ref: str = ""
    beds: float | None = None  # bedrooms (0 = studio), from a beds column or the floorplan name; None = not shown
    baths: float | None = None
    beds_ref: str = ""  # cell the bedroom count was read from
    prior_rent: float | None = None  # rent on the lease before this one, as printed (trade-outs)
    prior_rent_ref: str = ""
    move_in: date | None = None
    lease_kind: str = ""  # "New" or "Renewal" from a lease type column or move-in vs lease start; "" = not shown
    lease_kind_ref: str = ""
    date_issue: str = ""  # plain-English lease date problem found by _lease_date_checks ("" = none)
    finish: str = ""  # "Renovated" or "Classic" from a finish column or a plain word in the floorplan name; "" = not shown
    finish_ref: str = ""
    charge_words: dict[str, str] = field(default_factory=dict, repr=False)  # charge codes the mapping file explains

    @property
    def subsidized(self) -> bool:
        return bool(self.subsidy)

    @property
    def other_charges(self) -> float:
        return sum(a for c, a, _ in self.charges if charge_kind(c, self.charge_words) == "other")

    @property
    def effective_rent(self) -> float | None:
        """In-place rent less the recurring concession. None when there's no rent."""
        return None if not self.rent else self.rent - (self.concession or 0)


@dataclass
class RentRoll:
    units: list[Unit]
    columns: dict[str, str]  # field -> header text found
    header_ref: str
    result: Result
    unit_mix: list[dict]
    expirations: list[dict]
    as_of: date | None = None
    as_of_source: str = ""  # plain English: where the as-of date came from
    property_name: tuple[str, str] | None = None  # (name as printed, cell ref) from the title rows; None if not printed
    bed_mix: list[dict] = field(default_factory=list)  # units by bedroom count (empty when no unit shows one)
    headers: list[tuple[str, str, str | None]] = field(default_factory=list)  # (header text, cell, the field we read it as)


def _match_columns(row: list[Cell], known: dict[str, str] | None = None) -> dict[str, int]:
    """Field -> column. `known` = headers from the mapping file; they go first. Two columns it calls the same field
    settle nothing, so our rules pick between them."""
    headers = {i: _norm(c.text) for i, c in enumerate(row) if c.text}
    said = {i: known[n] for i in headers if known and (n := normalize_label(row[i].text)) in known}
    fields = list(said.values())
    found: dict[str, int] = {f: i for i, f in said.items() if f != "none" and fields.count(f) == 1}
    used: set[int] = set(found.values()) | {i for i, f in said.items() if f == "none"}
    for exact in (True, False):
        for f in FIELD_ORDER:
            if f in found:
                continue
            if f in ("concession", "beds", "baths", "prior_rent", "move_in", "lease_type", "finish") and not exact:
                continue
            for name in FIELDS[f]:
                n = _norm(name)
                hits = [
                    i for i, h in headers.items()
                    if i not in used and (h == n if exact else (n in h.split(" ") if " " not in n else n in h))
                ]
                if f == "rent" and not exact:
                    hits = [i for i in hits if not any(w in headers[i].split() for w in ("market", "concession", "discount", "prior", "previous", "old", "last", "expiring"))]
                if f == "balance":
                    hits = [i for i in hits if not any(w in headers[i] for w in ("deposit", "prepaid", "concession"))]
                if hits:
                    found[f] = hits[0]
                    used.add(hits[0])
                    break
    return found


def _combine_header_rows(top: list[Cell], bottom: list[Cell], carry_labels: bool = True) -> list[Cell] | None:
    """Join a two-row header into one row of labels ("Market" over "Rent" -> "Market Rent").

    A group label in the top row (e.g. a merged "Rent" cell over "Market" and "Lease") carries
    right across blank top cells, as long as the bottom row has a label there. Returns None
    when the bottom row doesn't look like the second line of a header (it holds a number or
    a date, or has fewer than two labels), or the top row holds a number.
    carry_labels=False for a PDF: it has no merged cells, so a blank above a label really is blank
    ("Market" over "Rent", then "Rent" alone, reads as Market Rent and Rent, not Market Rent twice)."""
    labels = [c for c in bottom if not c.is_empty]
    top_labels = [i for i, c in enumerate(top) if not c.is_empty]
    if not top_labels:
        return None  # a blank row above the header is not the header's first line
    first_bottom = next((i for i, c in enumerate(bottom) if not c.is_empty), 0)
    if len(top_labels) == 1 and top_labels[0] <= first_bottom and len(labels) >= 3:
        return None  # one cell at the far left over a full header row is a report title ("Rent Roll"), not a group label
    if len(labels) < 2 or any(not isinstance(c.value, str) or re.search(r":\s*[$\d]", c.text) for c in labels):
        return None
    if any(not c.is_empty and (not isinstance(c.value, str) or re.search(r"(:\s*[$\d]|\s\$?\d[\d,.]*%?$)", c.text.strip())) for c in top):
        return None  # a recap row ("Total Units 48") right above the header is not the header's first line
    width = max(len(top), len(bottom))
    out: list[Cell] = []
    carry = ""
    for i in range(width):
        t = top[i] if i < len(top) else None
        b = bottom[i] if i < len(bottom) else None
        t_text = t.text if t is not None and isinstance(t.value, str) else ""
        b_text = b.text if b is not None and isinstance(b.value, str) else ""
        if t_text:
            carry = t_text if carry_labels else ""
        elif not b_text:
            carry = ""
        top_part = t_text or (carry if b_text else "")
        text = f"{top_part} {b_text}".strip()
        ref = (t or b).ref if (t or b) is not None else ""
        out.append(Cell(text or None, ref))
    return out


def _find_header(grid: Grid, known: dict[str, str] | None = None) -> tuple[int, int, dict[str, int], list[Cell]] | None:
    """Return (header row index, rows the header takes, column map, header cells)."""
    best: tuple[int, int, dict[str, int], list[Cell]] | None = None
    for r, row in enumerate(grid[:40]):
        if any(isinstance(c.value, str) and RECAP_CELL.search(c.text) for c in row):
            continue  # "Unit Count: 2 | Market Rent: $3,000" is a recap, not a header
        candidates = [(1, row)]
        # A title line like "As Of = 11/30/2026" sits right above the header in printed reports; it is never half of a header.
        titled = any(isinstance(c.value, str) and (_AS_OF.search(c.value) or _TITLE_DATE.search(c.value)) for c in row)
        if r + 1 < len(grid) and not titled:
            combined = _combine_header_rows(row, grid[r + 1], carry_labels=not getattr(grid, "from_pdf", False))
            if combined is not None:
                candidates.append((2, combined))
        for height, cells in candidates:
            cols = _match_columns(cells, known)
            if "unit" not in cols:
                continue
            if best is None or len(cols) > len(best[2]):
                best = (r, height, cols, cells)
    if best and len(best[2]) >= 3:
        return best
    return None


# Status words a scan may misspell by a letter or two ('Occupred', 'Vacamt'); see _status_near.
_STATUS_VOCAB = ("occupied", "vacant", "notice", "unrented", "rented", "leased", "model", "down", "employee", "admin", "office",
                 "eviction", "current", "available", "ready", "make", "not", "non", "revenue", "pre")


def _status_near(raw: str) -> tuple[str, str | None]:
    """For a status read off a scan: each word swapped for the one status word it's a near-spelling of, if that makes
    the status readable. Returns (status, the respelled text) or ("unknown", None). The caller flags every one."""
    # Scanner dirt or a stray digit run into the word ('486Occupred', '§=6Vacant') is dropped from its front first.
    words = [re.sub(r"^[^a-z]+(?=[a-z]{4})", "", w) for w in _norm(raw).split(" ")]
    words = [w for w in words if w]
    fixed = []
    for w in words:
        if w in _STATUS_VOCAB or len(w) < 4:
            fixed.append(w)
            continue
        close = difflib.get_close_matches(w, _STATUS_VOCAB, n=2, cutoff=0.75)
        if len(close) == 1 or (len(close) == 2 and difflib.SequenceMatcher(None, w, close[0]).ratio() > difflib.SequenceMatcher(None, w, close[1]).ratio()):
            fixed.append(close[0])
        else:
            fixed.append(w)
    text = " ".join(fixed)
    if text == _norm(raw):
        return "unknown", None
    status = _status(text)
    return (status, text) if status != "unknown" else ("unknown", None)


def _status(raw: str) -> str:
    """Read a status. In compound statuses the first word decides: 'Notice-Unrented' is an occupied
    unit on notice (not yet re-leased), 'Vacant-Rented' is a vacant unit that's pre-leased."""
    s = _norm(raw)
    if not s:
        return "unknown"
    if s in STATUS_CODES:
        return STATUS_CODES[s]
    if NEGATED_STATUS.match(s) or s.startswith(PRELEASED):
        return "vacant"
    words = s.split(" ")
    if any(p in s for p in VACANT_PHRASES) and not any(w in OCCUPIED_WORDS for w in words):
        return "vacant"
    if any(w in s for w in NON_REVENUE_WORDS if " " in w) or any(w in words for w in NON_REVENUE_WORDS):
        return "non_revenue"
    for w in words:
        if w in VACANT_WORDS:
            return "vacant"
        if w in OCCUPIED_WORDS:
            return "occupied"
    if s.startswith("vacant"):
        return "vacant"
    if s.startswith("occupied"):
        return "occupied"
    return "unknown"


_RELEASED = re.compile(r"\b(re ?rented|re ?leased|rented|leased|pre ?leased|preleased)\b")
_NOT_RELEASED = re.compile(r"\b(unrented|unleased|not (re ?)?rented|not (re ?)?leased|available)\b")


def _lease_state(raw: str, status: str) -> str:
    """Notice and pre-lease state from the status words, the way PMS box scores split them:
    'Notice-Unrented' -> Notice, 'Notice-Rented' -> Notice, re-leased, 'Vacant-Rented' / 'Pre-Leased' -> Pre-leased.
    Blank when the status says neither."""
    s = _norm(raw)
    words = s.split(" ")
    released = bool(_RELEASED.search(s)) and not _NOT_RELEASED.search(s)
    if status == "occupied":
        if "evict" in s:
            return "Eviction"
        if "notice" in words or "ntv" in words or "notice to vacate" in s:
            return "Notice, re-leased" if released else "Notice"
    if status == "vacant" and (s.startswith(PRELEASED) or released):
        return "Pre-leased"
    return ""


def _is_heading_row(row: list[Cell], cols: dict[str, int], unit_cell: Cell) -> bool:
    """A group or section heading (e.g. '-> Property Name', 'Current/Notice/Vacant Residents'):
    text of several words in the unit column and nothing in any other mapped column."""
    if not isinstance(unit_cell.value, str) or len(_norm(unit_cell.text).split(" ")) < 3:
        return False
    others = [_get(row, cols, f) for f in cols if f != "unit"]
    return all(c is None or c.is_empty for c in others)


def _unreadable(cell: Cell) -> bool:
    """Text with a digit in a number column ("1,2OO", "9S0"): the number can't be read and would silently drop out."""
    return isinstance(cell.value, str) and bool(re.search(r"\d", cell.value))


def _is_mtm_code(code: str) -> bool:
    """A charge code that says month-to-month: 'mtm', 'mtmfee', 'MTM Premium', 'Month to Month Fee'."""
    n = _norm(code)
    return bool(re.match(r"^mtm", n.replace(" ", "")) or "month to month" in n or n.startswith("mo to mo"))


def _add_charge(unit: Unit, code_cell: Cell, amt_cell: Cell) -> None:
    unit.charges.append((code_cell.text, amt_cell.number, amt_cell.ref))


def _scan_plan_key(plan: str) -> str:
    """A floorplan name as OCR may print it, folded so misreads group together: 'Ci Classic', 'Cl Classx' and
    'C1 Classic' are one plan, and so are '81 Reno', '61 Reno' and 'B1 Reno' (B, 8 and 6 look alike on a scan).
    Words are cut to 3 letters ('Classi¢' = 'Classic'). Only used to group units for a warning."""
    words = re.findall(r"[^\W_]+", plan.upper())
    if not words:
        return ""
    first = words[0].translate(str.maketrans({"I": "1", "L": "1", "|": "1", "!": "1", "6": "8", "B": "8", "O": "0", "S": "5", "Z": "2"}))
    if re.fullmatch(r"[A-Z0-9]11+", first):
        first = first[:2]  # 'Bil' / 'Ail' = B1 / A1
    return " ".join([first] + [w[:3] for w in words[1:]])


def _scan_charge_fix(u: Unit, tc: Cell, got: float, page_text: dict[str, str]) -> tuple[str, str, str, float, str] | None:
    """A scanned unit whose charges miss its printed Total line: if exactly one cell (a charge or the Total itself) can
    be one character off from the page and make it tie, use that value (a fixed charge goes into u.charges)."""
    gap = tc.number - got
    hits = [(i, round(a + gap, 2)) for i, (_c, a, ref) in enumerate(u.charges)
            if a is not None and scanfix.looks_like(Cell(a, ref), round(a + gap, 2))]
    if scanfix.looks_like(tc, round(got, 2)):
        hits.append((-1, round(got, 2)))
    if len(hits) != 1:
        return None
    i, v = hits[0]
    if i < 0:
        return (u.unit, "Total line", tc.text, v, tc.ref)
    code, _a, ref = u.charges[i]
    u.charges[i] = (code, v, ref)
    return (u.unit, code, page_text.get(ref, ""), v, ref)


def _scan_charge_second_looks(grid, units: list[Unit], charge_totals: dict[str, Cell], off: list, charge_fixes: list,
                              page_text: dict[str, str], tol: float) -> list:
    """Scans only: units whose charges still miss their Total line get a second OCR look at every charge and the Total
    (PdfGrid.read_again, as on the T-12). A unit is fixed only when exactly one set of second readings (up to two
    cells) makes it tie to the cent. Returns the units still off; fixes go in charge_fixes, with '(read again)'."""
    from itertools import combinations, product

    by_unit = {u.unit: u for u in units}
    todo = [(uid, by_unit[uid], charge_totals[uid]) for uid, _why, _ref in off if uid in by_unit and charge_totals.get(uid) is not None]
    refs = [ref for _, u, tc in todo for ref in [*(r for _, _, r in u.charges), tc.ref]]
    looks = grid.read_again(refs) if refs else {}
    still = []
    done = set()
    for uid, u, tc in todo:
        cells = [(i, a, ref) for i, (_c, a, ref) in enumerate(u.charges)] + [(-1, tc.number, tc.ref)]
        options = {}
        for i, a, ref in cells:
            vals = {round(v, 2) for t in looks.get(ref, []) if (v := scanfix.shaped_value(t)) is not None}
            vals = [v for v in sorted(vals) if a is None or abs(v - a) >= 0.005]
            if vals:
                options[(i, ref)] = vals
        cur = {i: a for i, a, _ in cells}
        hits = []
        for n in (1, 2):
            for keys in combinations(options, n):
                for vals in product(*(options[k] for k in keys)):
                    trial = dict(cur)
                    trial.update({k[0]: v for k, v in zip(keys, vals)})
                    if None in trial.values():
                        continue
                    if abs(trial[-1] - sum(v for i, v in trial.items() if i >= 0)) <= tol:
                        hits.append(list(zip(keys, vals)))
            if hits:
                break
        if len(hits) != 1:
            continue
        for (i, ref), v in hits[0]:
            if i < 0:
                charge_fixes.append((uid, "Total line (read again)", tc.text, v, ref))
            else:
                code, _a, _r = u.charges[i]
                u.charges[i] = (code, v, ref)
                charge_fixes.append((uid, f"{code} (read again)", page_text.get(ref, ""), v, ref))
        done.add(uid)
    return [o for o in off if o[0] not in done]


def _row_rent_charge(row: list[Cell], cols: dict[str, int], known: dict[str, str] | None = None) -> bool:
    code_cell, amt_cell = _get(row, cols, "charge_code"), _get(row, cols, "charge_amount")
    return bool(code_cell is not None and charge_kind(code_cell.text, known) in ("rent", "subsidy") and amt_cell is not None and (amt_cell.number or 0) > 0)


def _get(row: list[Cell], cols: dict[str, int], f: str) -> Cell | None:
    i = cols.get(f)
    if i is None or i >= len(row):
        return None
    return row[i]


def _printed_totals_above(rows: list[list[Cell]]) -> dict[str, list[tuple[float, str, str]]]:
    """Read a recap block above the header ("Total Units 48", "Occupied Units: 45"). Only numbers already printed
    are read here; nothing is added up."""
    found: dict[str, list[tuple[float, str, str]]] = {}
    for row in rows:
        for i, cell in enumerate(row):
            if not isinstance(cell.value, str):
                continue
            raw = cell.text.strip()
            m = re.match(r"^(.*?[^\d\s$:])[\s:]+\$?\s*(\d[\d,]*(?:\.\d+)?)\s*$", raw)
            label = _norm(m.group(1) if m else raw)
            field_ = next((f for f, names in PRINTED_LABELS.items() if label in names), None)
            if field_ is None:
                continue
            if m:
                value, ref = float(m.group(2).replace(",", "")), cell.ref
            else:
                if field_ in ("occupied", "vacant") and "unit" not in label:
                    continue  # a bare "Occupied" or "Vacant" next to a number is often a percent
                nxt = next((c for c in row[i + 1 :] if not c.is_empty), None)
                if nxt is None or nxt.number is None or "%" in nxt.text:
                    continue
                value, ref = nxt.number, nxt.ref
            if field_ in ("units", "occupied", "vacant") and (value < 0 or value != int(value)):
                continue  # a percent or an average, not a count
            found.setdefault(field_, []).append((value, ref, "recap above the header"))
    return found


def _tie_out(printed: dict[str, list[tuple[float, str, str]]], units: list[Unit], occ: list[Unit], vac: list[Unit], flags: list[Flag],
             money_tol: float = 1.0) -> None:
    """Compare the parser's own sums with every total the file prints. Counts must match exactly; money within $1
    (to the cent for a scanned PDF, where a $1 gap is a misread digit)."""
    ours = {
        "units": (len(units), "unit count"),
        "occupied": (len(occ), "occupied units"),
        "vacant": (len(vac), "vacant units"),
        "market_rent": (sum(u.market_rent for u in units if u.market_rent is not None), "total market rent"),
        "rent": (sum(u.rent for u in units if u.rent is not None), "total in-place rent"),
    }
    have = {"market_rent": any(u.market_rent is not None for u in units), "rent": any(u.rent is not None for u in units)}
    for f, entries in printed.items():
        if not have.get(f, True):
            continue  # nothing in the unit rows to compare with
        value, label = ours[f]
        money = f in ("market_rent", "rent")
        tol = money_tol if money else 0.0
        fmt = (lambda v: f"{v:,.2f}") if money else (lambda v: f"{v:,.0f}")
        first_v, first_ref, _ = entries[0]
        for v, ref, where in entries[1:]:
            if abs(v - first_v) > tol:
                flags.append(Flag("warning", "rent_roll", f"The file prints two different {label} figures: {fmt(first_v)} ({first_ref}) and {fmt(v)} ({where}, {ref}).", ref))
        for v, ref, where in entries:
            if abs(v - value) > tol:
                flags.append(Flag("error", "rent_roll", f"File's {label} {fmt(v)} ({where}) doesn't match the unit rows: {fmt(value)}.", ref))
            else:
                flags.append(Flag("info", "rent_roll", f"{label[0].upper() + label[1:]} ties to the file's {where} ({fmt(v)}).", ref))


def _unit_rows_under(grid: Grid, found: tuple) -> int:
    h_idx, h_rows, cols, _ = found
    n = 0
    for row in grid[h_idx + h_rows :]:
        c = _get(row, cols, "unit")
        st = _get(row, cols, "status")
        future = st is not None and any(w in _norm(st.text) for w in FUTURE_WORDS) and _status(st.text) == "unknown"
        if c is not None and not c.is_empty and not future and not _norm(c.text).startswith(TOTAL_WORDS) and not _norm(c.text).endswith("total"):
            n += 1
    return n


def pick_sheet(grids: Iterable[Grid], known: dict[str, str] | None = None) -> Grid:
    """The first sheet with a rent roll header and at least two unit rows under it, so a cover, notes or
    property-summary sheet in front is skipped. Falls back to the first sheet with a header, then the first sheet."""
    first: Grid | None = None
    with_header: Grid | None = None
    for grid in grids:
        first = grid if first is None else first
        found = _find_header(grid, known)
        if not found:
            continue
        with_header = grid if with_header is None else with_header
        if _unit_rows_under(grid, found) >= 2:
            return grid
    return with_header or first or []


# Report titles that mean the file is an A/R aging or delinquency report, not a rent roll.
NOT_A_RENT_ROLL = re.compile(r"\baged\s+receivables?\b|\breceivables?\s+aging\b|\ba\s*/\s*r\s+aging\b|\baging\s+(report|detail|summary)\b|"
                             r"\bdelinquen(cy|t)\s+(report|detail|summary)\b", re.I)
_AS_OF = re.compile(r"\bas\s+of\b(?:\s+date)?\s*[:=]?\s*(.*)$", re.I)
# A title like "Rent Roll - November 30, 2026" or "Rent Roll for 11/30/2026".
_TITLE_DATE = re.compile(r"rent\s*roll\b.*?(\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2}|[A-Za-z]{3,9}\.? \d{1,2},? \d{4})\s*$", re.I)
_LONG_DATE_FORMATS = ("%B %d, %Y", "%B %d %Y", "%b %d %Y", "%d %B %Y", "%m.%d.%Y")


def _read_as_of_text(text: str) -> date | None:
    text = text.strip().rstrip(".")
    for candidate in (text, text.split(" ")[0]):
        d = parse_date(candidate)
        if d is not None:
            return d
    for fmt in _LONG_DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def find_as_of(grid: Grid, h_idx: int) -> tuple[date, str] | None:
    """The 'as of' date printed in the title rows above the header ('Rent Roll as of 11/30/2026',
    or an 'As of' cell with the date in the next cell). Returns (date, cell ref)."""
    for r, row in enumerate(grid[:h_idx]):
        for i, c in enumerate(row):
            if not isinstance(c.value, str):
                continue
            t = _TITLE_DATE.search(c.value)
            if t and (d := _read_as_of_text(t.group(1).replace(".", ""))) is not None:
                return d, c.ref
            m = _AS_OF.search(c.value)
            if not m:
                continue
            if m.group(1).strip():
                d = _read_as_of_text(m.group(1))
                if d is not None:
                    return d, c.ref
            # The date in the next cell to the right, or right below the label.
            below = [grid[r + 1][i]] if r + 1 < h_idx and i < len(grid[r + 1]) else []
            for nxt in row[i + 1 : i + 3] + below:
                if isinstance(nxt.value, date):
                    return nxt.value, nxt.ref
                if isinstance(nxt.value, str) and (d := _read_as_of_text(nxt.value)) is not None:
                    return d, nxt.ref
    return None


def _subsidy_metrics(units: list[Unit], occ: list[Unit], m: list[Metric], flags: list[Flag]) -> None:
    """Subsidized and market-rate units side by side, so program rents are never read as market rents.
    Adds nothing when no unit is subsidized."""
    sub = [u for u in units if u.subsidized]
    if not sub:
        return
    where = sorted({u.subsidy.split(":")[0] for u in sub})
    m.append(Metric("Subsidized / affordable units", len(sub), f"Units marked by a subsidy word ({', '.join(where)}): {', '.join(u.unit for u in sub)}"))
    sub_mkt = [u for u in sub if u.market_rent is not None]
    if sub_mkt:
        m.append(Metric("Market rent, subsidized units (monthly)", sum(u.market_rent for u in sub_mkt), f"Sum of market rent over {len(sub_mkt)} subsidized units"))
    sub_paid = [u for u in occ if u.subsidized and u.rent]
    if sub_paid:
        m.append(Metric("In-place rent, subsidized units (monthly)", sum(u.rent for u in sub_paid), f"Sum of in-place rent over {len(sub_paid)} occupied subsidized units"))
    mr_paid = [u for u in occ if not u.subsidized and u.rent]
    if mr_paid:
        m.append(Metric("In-place rent, market-rate units (monthly)", sum(u.rent for u in mr_paid), f"Sum of in-place rent over {len(mr_paid)} occupied units with no subsidy marked"))
        both = [u for u in mr_paid if u.market_rent]
        if both:
            ltl = sum(u.market_rent - u.rent for u in both)
            mk = sum(u.market_rent for u in both)
            m.append(Metric("Loss-to-lease, market-rate units only (monthly)", ltl, f"Market minus in-place rent over {len(both)} occupied units with no subsidy marked"))
            m.append(Metric("Loss-to-lease %, market-rate units only", ltl / mk if mk else None, "Market-rate loss-to-lease / market rent of those same units"))
    flags.append(Flag("warning", "rent_roll", f"{len(sub)} subsidized or affordable unit(s): {', '.join(f'{u.unit} ({u.subsidy})' for u in sub)}. "
                      "Their rents are set by a program, not the market, and the loss-to-lease above includes them; see the market-rate-only figures. "
                      "Confirm the program, its rent limits and when restrictions end.", sub[0].subsidy_ref))


FIELD_NAMES = {"lease_start": "lease start", "lease_end": "lease end", "move_in": "move-in"}
# Concession and other-charge metric names (shared with workbook.py and the Model Link tab).
CONC = {
    "count": "Units with a concession (occupied)",
    "total": "Concessions, occupied units (monthly)",
    "effective": "Effective rent, occupied units (monthly)",
    "avg_effective": "Average effective rent (occupied)",
    "pct": "Concessions % of in-place rent",
    "other": "Other monthly charges, occupied units",
    "other_per_unit": "Other monthly charges per occupied unit",
}
# Rollover metric names (shared with workbook.py and the Model Link tab).
EXP = {
    "count": "Leases expiring in the next 12 months",
    "rent": "In-place rent expiring in the next 12 months (monthly)",
    "pct": "% of in-place rent expiring in the next 12 months",
    "mtm_pct": "% of in-place rent month-to-month or past lease end",
}


def _expiration_bucket(u: "Unit", as_of: date) -> str:
    """'mtm' (month-to-month or past its end), 'YYYY-MM' (next 12 months), '12+ months', or 'none' (no end date)."""
    if u.month_to_month:
        return "mtm"
    if u.lease_end is None:
        return "none"
    if u.lease_end < as_of:
        return "mtm"
    months = (u.lease_end.year - as_of.year) * 12 + (u.lease_end.month - as_of.month)
    return f"{u.lease_end.year}-{u.lease_end.month:02d}" if months < 12 else "12+ months"


RECENT_DAYS = 90  # "recent leases" window for the trade-out read
RECENT = {
    "count": f"Leases starting in the last {RECENT_DAYS} days",
    "avg": f"Average rent, leases starting in the last {RECENT_DAYS} days",
    "vs_market": "Recent leases vs their market rent (%)",
    "vs_others": "Recent leases vs all other in-place leases (%)",
}


def trade_name(kind: str, what: str) -> str:
    """Metric names for trade-outs. kind: "New", "Renewal" or "All"; what: count, avg, dollars, pct."""
    label = {"New": "new leases", "Renewal": "renewals", "All": "recent leases"}[kind]
    return {
        "count": f"{label.capitalize()} in the last {RECENT_DAYS} days",
        "avg": f"Average rent, {label} in the last {RECENT_DAYS} days",
        "dollars": f"Trade-out, {label} (average $ per lease)",
        "pct": f"Trade-out, {label} (%)",
    }[what]


def _trade_out_metrics(recent: list["Unit"], cols: dict[str, int], columns: dict[str, str], m: list[Metric], flags: list[Flag]) -> None:
    """New vs renewal and trade-outs for leases that started in the recent window. Only what the file shows."""
    has_kind = any(u.lease_kind for u in recent) or "move_in" in cols or "lease_type" in cols
    if not has_kind and "prior_rent" not in cols:
        return
    kinds = ("New", "Renewal") if has_kind else ("All",)
    for kind in kinds:
        us = [u for u in recent if kind == "All" or u.lease_kind == kind]
        m.append(Metric(trade_name(kind, "count"), len(us),
                        "Recent leases (see above)" + ("" if kind == "All" else f" marked {kind.lower()} by the lease type column or move-in vs lease start")))
        if not us:
            continue
        m.append(Metric(trade_name(kind, "avg"), sum(u.rent for u in us) / len(us), "In-place rent of those leases / their count"))
        if "prior_rent" in cols:
            pr = [u for u in us if u.prior_rent and u.prior_rent > 0]
            if pr:
                m.append(Metric(trade_name(kind, "dollars"), sum(u.rent - u.prior_rent for u in pr) / len(pr),
                                f"Average of in-place rent minus '{columns['prior_rent']}' over {len(pr)} leases with a prior rent"))
                m.append(Metric(trade_name(kind, "pct"), sum(u.rent for u in pr) / sum(u.prior_rent for u in pr) - 1,
                                f"Their in-place rent / their '{columns['prior_rent']}', minus 1"))
    if has_kind:
        unsure = [u for u in recent if not u.lease_kind]
        if unsure:
            flags.append(Flag("info", "rent_roll", f"{len(unsure)} recent lease(s) don't say new or renewal (no lease type and no move-in date): "
                              f"{', '.join(u.unit for u in unsure[:10])}{'...' if len(unsure) > 10 else ''}. They're left out of the new / renewal split.", unsure[0].row_ref))
        if "move_in" in cols and "lease_type" not in cols:
            flags.append(Flag("info", "rent_roll", f"New lease vs renewal read from '{columns['move_in']}': a move-in more than {RENEWAL_GAP_DAYS} days before the lease start is a renewal."))
    if "prior_rent" in cols:
        flags.append(Flag("info", "rent_roll", f"Trade-outs use '{columns['prior_rent']}' as the rent on the lease before. A unit that sat vacant may print its last rent from months ago; check big swings."))


def header_ref_balance(owe: list[Unit]) -> str:
    return owe[0].balance_ref if owe else ""


def _leasing_metrics(units: list[Unit], occ: list[Unit], vac: list[Unit], cols: dict[str, int], columns: dict[str, str],
                     as_of: date, m: list[Metric], flags: list[Flag]) -> None:
    """What an acquisitions team asks right after occupancy: leased %, exposure, notices, evictions, month-to-month
    vs holdover, rent per sq ft, what recent leases signed at, and who owes money. Each only when the file shows it."""
    total = len(units)
    state = lambda s: [u for u in units if u.lease_state == s]  # noqa: E731
    notice, released, pre, evict = state("Notice"), state("Notice, re-leased"), state("Pre-leased"), state("Eviction")
    if "status" in cols and (notice or released or pre):
        m.append(Metric("Units on notice, not re-leased", len(notice), "Occupied units whose status says notice / NTV and not rented or leased"))
        m.append(Metric("Units on notice, re-leased", len(released), "Occupied units whose status says notice and rented / leased"))
        m.append(Metric("Vacant units, pre-leased", len(pre), "Vacant units whose status says rented, leased or pre-leased"))
        m.append(Metric("Leased %", (len(occ) - len(notice) + len(pre)) / total,
                        "(Occupied - on notice not re-leased + vacant pre-leased) / total units"))
        m.append(Metric("Exposure %", (len(vac) - len(pre) + len(notice)) / total,
                        "(Vacant not pre-leased + on notice not re-leased) / total units"))
    elif "status" in cols:
        flags.append(Flag("info", "rent_roll", "The status column doesn't say which units are on notice or pre-leased, so leased % and exposure aren't shown (they'd just repeat occupancy). Get them from the property's box score."))
    if evict:
        m.append(Metric("Units in eviction", len(evict), "Occupied units whose status mentions eviction"))
        flags.append(Flag("warning", "rent_roll", f"{len(evict)} unit(s) in eviction: {', '.join(u.unit for u in evict)}. They count as occupied with their rent in place; ask what's owed and when they'll turn.", evict[0].row_ref))
    if "lease_end" in cols:
        mtm = [u for u in occ if u.month_to_month]
        hold = [u for u in occ if not u.month_to_month and u.lease_end is not None and u.lease_end < as_of]
        m.append(Metric("Month-to-month leases", len(mtm), "Occupied units whose lease end says MTM / month-to-month"))
        m.append(Metric("Leases past their end date (holdover)", len(hold), f"Occupied units whose lease end is before the as-of date ({as_of.isoformat()})"))
    both = [u for u in units if u.sqft and u.market_rent is not None]
    if both:
        m.append(Metric("Average market rent per sq ft", sum(u.market_rent for u in both) / sum(u.sqft for u in both),
                        f"Market rent / sq ft over {len(both)} units with both"))
    paid_sf = [u for u in occ if u.sqft and u.rent]
    if paid_sf:
        m.append(Metric("Average in-place rent per sq ft (occupied)", sum(u.rent for u in paid_sf) / sum(u.sqft for u in paid_sf),
                        f"In-place rent / sq ft over {len(paid_sf)} occupied units with both"))
    if "lease_start" in cols:
        start = date.fromordinal(as_of.toordinal() - RECENT_DAYS)
        recent = [u for u in occ if u.rent and u.lease_start is not None and start < u.lease_start <= as_of]
        others = [u for u in occ if u.rent and u not in recent]
        m.append(Metric(RECENT["count"], len(recent),
                        f"Occupied units with a lease start after {start.isoformat()} and on or before {as_of.isoformat()}; new leases and renewals (the file doesn't say which)"))
        if recent:
            avg_recent = sum(u.rent for u in recent) / len(recent)
            m.append(Metric(RECENT["avg"], avg_recent, "In-place rent of those units / their count"))
            mk = [u for u in recent if u.market_rent]
            if mk:
                m.append(Metric(RECENT["vs_market"], sum(u.rent for u in mk) / sum(u.market_rent for u in mk) - 1,
                                f"In-place / market rent over {len(mk)} recent leases with a market rent, minus 1"))
            if others:
                # Same units' mix matters: a recent 3-bed vs older 1-beds isn't a trade-out. Compare per floorplan only in the Unit Mix.
                m.append(Metric(RECENT["vs_others"], avg_recent / (sum(u.rent for u in others) / len(others)) - 1,
                                f"Average recent rent / average rent of the other {len(others)} occupied units, minus 1 (not mix-adjusted)"))
        _trade_out_metrics(recent, cols, columns, m, flags)
    if "balance" in cols:
        owe = [u for u in units if (u.balance or 0) > 0]
        credit = [u for u in units if (u.balance or 0) < 0]
        m.append(Metric("Units with a balance owed", len(owe), f"Units with a positive '{columns['balance']}'"))
        m.append(Metric("Balances owed (total)", sum(u.balance for u in owe), f"Sum of positive '{columns['balance']}' values"))
        if credit:
            m.append(Metric("Prepaid / credit balances (total)", sum(u.balance for u in credit), f"Sum of negative '{columns['balance']}' values"))
        big = [u for u in owe if u.rent and u.balance > u.rent]
        m.append(Metric("Units owing more than one month's rent", len(big), "Balance owed > that unit's in-place rent"))
        if owe:
            flags.append(Flag("info", "rent_roll", f"{len(owe)} unit(s) owe a total of {sum(u.balance for u in owe):,.2f} as of the rent roll date. The rent roll doesn't age it; ask for the delinquency / aged receivables report.", header_ref_balance(owe)))


_BB_PATTERNS = (
    # 1x1, 2 x 2, 2x2.5 (bedrooms x bathrooms), as a word of its own so "A1x" or "12x40" plan codes don't match
    re.compile(r"(?<![\d.])([0-6])\s*x\s*([1-5](?:\.5)?)(?![\d.])"),
    # 2 BR / 2 BA, 2 Bed 1 Bath, 2bd2ba, 1 Bedroom 1 Bathroom
    re.compile(r"(?<![\d.])([0-6])\s*(?:br|bd|bed|beds|bedroom|bedrooms)\b[^\d]{0,6}([1-5](?:\.5)?)\s*(?:ba|bath|baths|bathroom|bathrooms)\b"),
    re.compile(r"(?<![\d.])([0-6])\s*(?:br|bd|bed|beds|bedroom|bedrooms)(?:\b|(?=\d))[^\d]{0,6}([1-5](?:\.5)?)\s*(?:ba|bath|baths|bathroom|bathrooms)\b"),
    # 1/1 or 2/1.5, only when that is the whole label (a BD/BA column)
    re.compile(r"^([0-6])\s*/\s*([1-5](?:\.5)?)$"),
)
_BEDS_ONLY = re.compile(r"(?<![\d.])([0-6])\s*(?:br|bd|bed|beds|bedroom|bedrooms)\b")
_STUDIO = re.compile(r"\b(studio|efficiency|eff)\b")


def bed_bath(text: str) -> tuple[float | None, float | None] | None:
    """Bedrooms and bathrooms from a floorplan label, by plain patterns. None when the label doesn't say."""
    t = re.sub(r"\s+", " ", (text or "").lower().replace("-", " ").replace("_", " ")).strip()
    if not t or re.search(r"\b(jr|junior)\b", t):
        return None  # a junior one-bedroom is a studio to some and a 1 bed to others: not ours to pick
    for p in _BB_PATTERNS:
        if (mt := p.search(t)):
            return float(mt.group(1)), float(mt.group(2))
    if _STUDIO.search(t):
        mt = re.search(r"([1-5](?:\.5)?)\s*(?:ba|bath|baths)\b", t)
        return 0.0, float(mt.group(1)) if mt else None
    if (mt := _BEDS_ONLY.search(t)):
        return float(mt.group(1)), None
    return None


def bed_label(beds: float | None) -> str:
    if beds is None:
        return "Not shown"
    if beds == 0:
        return "Studio"
    return "4+ bed" if beds >= 4 else f"{int(beds)} bed"


BED_GROUPS = ("Studio", "1 bed", "2 bed", "3 bed", "4+ bed", "Not shown")


def _bed_mix(units: list[Unit]) -> list[dict]:
    rows = []
    total = len(units)
    for label in BED_GROUPS:
        us = [u for u in units if bed_label(u.beds) == label]
        if not us:
            continue
        o = [u for u in us if u.status == "occupied"]
        s = [u.sqft for u in us if u.sqft]
        mr = [u.market_rent for u in us if u.market_rent is not None]
        ip = [u.rent for u in o if u.rent]
        rows.append({
            "Bedrooms": label,
            "Units": len(us),
            "% of units": len(us) / total,
            "Occupied": len(o),
            "Occupancy": len(o) / len(us),
            "Avg sq ft": sum(s) / len(s) if s else None,
            "Avg market rent": sum(mr) / len(mr) if mr else None,
            "Avg in-place rent (occupied)": sum(ip) / len(ip) if ip else None,
        })
    return rows


def _read_beds(u: Unit, row: list[Cell], cols: dict[str, int], fp_cell: Cell | None, flags: list[Flag]) -> None:
    """Beds/baths columns win; otherwise the floorplan label. A count that can't be read is flagged, never guessed."""
    for f in ("beds", "baths"):
        c = _get(row, cols, f)
        if c is None or c.is_empty:
            continue
        n = c.number
        if n is None or n < 0 or n > 10 or (n * 2) % 1:
            flags.append(Flag("warning", "rent_roll", f"Unit {u.unit}: {f} '{c.text}' isn't a count we can read; left blank.", c.ref))
            continue
        if f == "beds":
            u.beds, u.beds_ref = n, c.ref
        else:
            u.baths = n
    if u.beds is None and fp_cell is not None and (bb := bed_bath(fp_cell.text)):
        u.beds, u.beds_ref = bb[0], fp_cell.ref
        if u.baths is None:
            u.baths = bb[1]


DATE_CHECK_METRIC = "Units with a lease date issue"
# Lease date limits (rr_max_lease_months, rr_oldest_lease_year, rr_future_lease_years) are in oyu/thresholds.py.


def _months(a: date, b: date) -> int:
    return (b.year - a.year) * 12 + (b.month - a.month)


def _lease_date_checks(units: list[Unit], as_of: date, flags: list[Flag]) -> list[Unit]:
    """Plain checks on each unit's lease dates. Each problem is a warning naming the cell; nothing is changed."""
    th = current()
    MAX_LEASE_MONTHS, OLDEST_YEAR, FUTURE_YEARS = int(th["rr_max_lease_months"]), int(th["rr_oldest_lease_year"]), int(th["rr_future_lease_years"])
    bad: list[Unit] = []
    future: list[Unit] = []
    for u in units:
        s, e = u.lease_start, u.lease_end
        issues = []
        for d, what, ref in ((s, "lease start", u.refs.get("lease_start")), (e, "lease end", u.refs.get("lease_end")),
                             (u.move_in, "move-in", u.refs.get("move_in"))):
            if d and (d.year < OLDEST_YEAR or d.year > as_of.year + FUTURE_YEARS):
                issues.append((f"{what} {d.isoformat()} looks like a typo", ref))
        if s and e and e <= s:
            issues.append((f"lease end {e.isoformat()} is on or before lease start {s.isoformat()}", u.refs.get("lease_end")))
        elif s and e and _months(s, e) > MAX_LEASE_MONTHS:
            issues.append((f"lease runs {_months(s, e)} months ({s.isoformat()} to {e.isoformat()}), over {MAX_LEASE_MONTHS}", u.refs.get("lease_end")))
        if u.status == "occupied" and s and s > as_of and not (u.move_in and u.move_in <= as_of):
            future.append(u)  # usually a renewal signed early; a note, not a problem
        if u.move_in and s and (u.move_in - s).days > RENEWAL_GAP_DAYS:
            issues.append((f"move-in {u.move_in.isoformat()} is after lease start {s.isoformat()}", u.refs.get("move_in") or u.row_ref))
        if u.status == "vacant" and e and e > as_of and u.tenant and _status(u.tenant) != "vacant":
            issues.append((f"vacant, but has a resident ({u.tenant}) with a lease to {e.isoformat()}", u.refs.get("lease_end")))
        if issues:
            u.date_issue = "; ".join(t for t, _ in issues)
            bad.append(u)
            for text, ref in issues:
                flags.append(Flag("warning", "rent_roll", f"Unit {u.unit}: {text}. Check the lease dates.", ref or u.row_ref))
    if future:
        flags.append(Flag("info", "rent_roll", f"{len(future)} occupied unit(s) have a lease starting after the as-of date ({as_of.isoformat()}): "
                          f"{', '.join(u.unit for u in future[:10])}{'...' if len(future) > 10 else ''}. Usually a renewal signed early, counted as occupied "
                          "at its printed rent. If one is a new resident who hasn't moved in, set it to vacant on the review screen.",
                          future[0].refs.get("lease_start") or future[0].row_ref))
    return bad


RENOVATED_WORDS = ("renovated", "reno", "upgraded", "upgrade", "premium", "yes", "y", "r")
CLASSIC_WORDS = ("classic", "unrenovated", "not renovated", "original", "standard", "no", "n", "c", "legacy")
FLOORPLAN_RENO = re.compile(r"\b(renovated|reno|upgraded)\b")
FLOORPLAN_CLASSIC = re.compile(r"\b(classic|unrenovated|original)\b")


def _read_finish(u: Unit, row: list[Cell], cols: dict[str, int], unknown: list[Cell]) -> None:
    """Renovated or classic: a finish column wins (whole-word values only); otherwise a plain word in the floorplan name
    ("A1 Renovated", "B2 Classic"). A one-letter code like "A1R" is never read: that would be a guess."""
    c = _get(row, cols, "finish")
    if c is not None and not c.is_empty:
        w = _norm(c.text)
        if w in CLASSIC_WORDS or FLOORPLAN_CLASSIC.search(w) or w.startswith("not "):  # "not renovated" before "renovated"
            u.finish, u.finish_ref = "Classic", c.ref
        elif w in RENOVATED_WORDS or FLOORPLAN_RENO.search(w):
            u.finish, u.finish_ref = "Renovated", c.ref
        else:
            unknown.append(c)
        return
    fp = _norm(u.floorplan or "")
    if FLOORPLAN_CLASSIC.search(fp):  # "unrenovated" contains "renovated": check classic words first
        u.finish, u.finish_ref = "Classic", u.refs.get("floorplan", u.row_ref)
    elif FLOORPLAN_RENO.search(fp):
        u.finish, u.finish_ref = "Renovated", u.refs.get("floorplan", u.row_ref)


RENEWAL_GAP_DAYS = 31  # a move-in more than this many days before the lease start means the resident renewed


def _read_lease_kind(u: Unit, row: list[Cell], cols: dict[str, int], serial_dates: dict[str, list[Cell]], unknown: list[Cell]) -> None:
    """New lease or renewal: a lease type column wins; otherwise a move-in date well before the lease start is a renewal."""
    mi_cell = _get(row, cols, "move_in")
    u.move_in = _lease_date(mi_cell, "move_in", serial_dates) if mi_cell is not None else None
    if mi_cell is not None:
        u.refs["move_in"] = mi_cell.ref
    lt = _get(row, cols, "lease_type")
    if lt is not None and not lt.is_empty:
        words = f" {_norm(lt.text)} "
        if "renew" in words:
            u.lease_kind, u.lease_kind_ref = "Renewal", lt.ref
            return
        if any(f" {w} " in words for w in ("new", "new lease", "move in", "first", "initial")):
            u.lease_kind, u.lease_kind_ref = "New", lt.ref
            return
        unknown.append(lt)
    if u.move_in and u.lease_start:
        gap = (u.lease_start - u.move_in).days
        u.lease_kind = "Renewal" if gap > RENEWAL_GAP_DAYS else "New"
        u.lease_kind_ref = mi_cell.ref


def _concession_flags(units: list[Unit], cols: dict[str, int], columns: dict[str, str], header_row: list[Cell],
                      signs: set[bool], flags: list[Flag]) -> None:
    if "concession" in cols:
        ref = header_row[cols["concession"]].ref
        flags.append(Flag("info", "rent_roll", f"'{columns['concession']}' read as a recurring monthly concession per unit: effective rent = in-place rent less it. "
                          "If your system prints a one-time or whole-lease concession here, the effective rent numbers are wrong; check a few units.", ref))
        if len(signs) > 1:
            flags.append(Flag("warning", "rent_roll", f"'{columns['concession']}' has both positive and negative amounts. Each is read as a discount off rent; "
                              "check whether some are reversals or charges.", ref))
    for u in units:
        if not u.concession:
            continue
        if u.status != "occupied":
            flags.append(Flag("info", "rent_roll", f"Unit {u.unit}: concession {u.concession:,.2f} on a unit that isn't occupied; left out of the concession totals.", u.concession_ref))
        elif u.rent and u.concession > current()["rr_concession_rent_share"] * u.rent:
            flags.append(Flag("warning", "rent_roll", f"Unit {u.unit}: concession {u.concession:,.2f} is more than {current()['rr_concession_rent_share']:.0%} of the rent ({u.rent:,.2f}). "
                              "It may be a one-time or whole-lease amount, not monthly; check it.", u.concession_ref))
        elif not u.rent:
            flags.append(Flag("info", "rent_roll", f"Unit {u.unit}: concession {u.concession:,.2f} with no in-place rent; left out of the concession totals.", u.concession_ref))


def _lease_date(cell: Cell | None, field: str, serial_dates: dict[str, list[Cell]]) -> date | None:
    """A lease date from a date cell, date text, or an Excel date number (recorded so it can be flagged)."""
    if cell is None:
        return None
    if isinstance(cell.value, date):
        return cell.value
    d = excel_serial_date(cell.value)
    if d is not None:
        serial_dates.setdefault(field, []).append(cell)
        return d
    return parse_date(cell.text)


def parse_rent_roll(grid: Grid, as_of: date | None = None, unit_status: dict[str, str] | None = None,
                    mapping: Mapping | None = None) -> RentRoll:
    """unit_status: statuses set by hand on the review screen, unit name -> occupied / vacant / non_revenue.
    They win over the file's status word, and each one is listed on the Flags tab.
    mapping: what the user's mapping file says statuses, charge codes and column headers mean; it wins over our rules."""
    words = (mapping or DEFAULT_MAPPING).words
    charge_words = words["charge"]

    def read_status(text: str) -> str:
        return words["status"].get(normalize_label(text)) or _status(text)

    unit_status = dict(unit_status or {})
    for k, v in unit_status.items():
        if v not in UNIT_STATUSES:
            raise ValueError(f"Unit {k}: status '{v}' should be one of {', '.join(UNIT_STATUSES)}.")
    result = Result()
    flags = result.flags
    hi, lo = current()["rr_rent_high_multiple"], current()["rr_rent_low_multiple"]  # rent vs market typo check (oyu/thresholds.py)
    found = _find_header(grid, words["header"])
    if not found:
        raise ValueError(
            "Couldn't find the rent roll header row. Expected a row with a Unit column plus at least two of: "
            "floorplan, sq ft, market rent, rent, status, lease dates."
        )
    h_idx, h_rows, cols, header_row = found
    title = next((c for row in grid[:h_idx] for c in row if isinstance(c.value, str) and NOT_A_RENT_ROLL.search(c.value)), None)
    if title is not None and "market_rent" not in cols:
        flags.append(Flag("error", "rent_roll", f"This looks like a receivables / delinquency report ('{title.text}'), not a rent roll: it lists who owes "
                          "money, not every unit. Its unit count, occupancy and rents would be wrong. Upload the rent roll here; the aging report "
                          "is for checking balances.", title.ref))
    printed_as_of = find_as_of(grid, h_idx)
    if as_of is not None:
        as_of_source = "the date you entered"
        if printed_as_of and printed_as_of[0] != as_of:
            flags.append(Flag("warning", "rent_roll", f"The file says it's as of {printed_as_of[0].isoformat()}, but the date entered is {as_of.isoformat()}. Lease expirations use the date entered; check which one is right.", printed_as_of[1]))
    elif printed_as_of:
        as_of, as_of_source = printed_as_of[0], f"printed in the file at {printed_as_of[1]}"
        flags.append(Flag("info", "rent_roll", f"Rent roll as-of date {as_of.isoformat()} read from the file.", printed_as_of[1]))
    else:
        as_of, as_of_source = date.today(), "today (no date found in the file)"
        if "lease_end" in cols:
            flags.append(Flag("warning", "rent_roll", f"No 'as of' date found in the file and none entered, so today ({as_of.isoformat()}) is used. Lease expirations and expired leases depend on it: enter the rent roll's date if it isn't today."))
    columns = {f: header_row[i].text for f, i in cols.items()}
    if h_rows == 2:
        flags.append(Flag("info", "rent_roll", f"Header spans two rows (rows {h_idx + 1} and {h_idx + 2}); read as: {', '.join(c.text for c in header_row if c.text)}.", grid[h_idx][0].ref if grid[h_idx] else ""))
    for f in ("market_rent", "rent", "status", "sqft", "lease_end"):
        if f == "rent" and "charge_amount" in cols:
            continue  # multi-line charge format: rent comes from the rent charge rows
        if f not in cols:
            flags.append(Flag("warning", "rent_roll", f"No '{f.replace('_', ' ')}' column found; related metrics are skipped or inferred."))

    multi_charge = "charge_amount" in cols and "rent" not in cols
    if multi_charge:
        flags.append(Flag("info", "rent_roll", "One row per lease charge: in-place rent is the sum of rent charges (codes: " + ", ".join(sorted(RENT_CHARGE_CODES)) + "); other charges are kept separately.", header_row[cols["charge_amount"]].ref))
    units: list[Unit] = []
    serial_dates: dict[str, list[Cell]] = {}  # lease date columns holding Excel date numbers
    unreadable_dates: list[Cell] = []
    scanned = getattr(grid, "scanned", False)  # read off a scan with OCR: statuses may be misspelled
    ocr_statuses: list[tuple[str, str, str, str]] = []  # (unit, as read, respelled, ref)
    charge_totals: dict[str, Cell] = {}  # unit -> its printed "Total" charge line (a rent roll with lease charges)
    seen: dict[str, str] = {}
    printed = _printed_totals_above(grid[:h_idx])  # field -> [(value, cell ref, where)]
    conc_signs: set[bool] = set()  # signs seen in the concession column (True = positive)
    kind_unknown: list[Cell] = []  # lease type values that say neither new nor renewal
    finish_unknown: list[Cell] = []  # finish values that say neither renovated nor classic
    in_future = False
    after_future_row = False  # charge rows under a skipped future/applicant row belong to that row, not the unit above
    skipped_future = 0
    unreadable_refs: set[str] = set()
    prefixed: dict[str, str] = {}  # "2-101" -> "101", units named with their building
    # Units numbered per building (Bldg 1 #101 and Bldg 2 #101): name every unit building-unit so none is dropped as a duplicate.
    per_building = False
    if "building" in cols:
        seen_in: dict[str, set[str]] = defaultdict(set)
        for row in grid[h_idx + h_rows :]:
            uc, bc = _get(row, cols, "unit"), _get(row, cols, "building")
            if uc is not None and bc is not None and not uc.is_empty and not bc.is_empty:
                t = _norm(uc.text)
                if not (t.startswith(TOTAL_WORDS) or t.endswith(("total", "subtotal"))):
                    seen_in[uc.text].add(bc.text)
        repeats = sum(len(bs) > 1 for bs in seen_in.values())
        # Real per-building numbering repeats many unit numbers. On a scan, one smudged Bldg cell ("o7" next to "7")
        # makes a single repeat; that must not rename every unit (it broke the A/R match), so a scan needs two.
        per_building = repeats >= (2 if scanned else 1)
    # A scan sorted by unit number: unit numbers misread out of order ('102' between 5101 and 5103) are renumbered
    # only where exactly one ascending numbering fits the digits on the page (oyu/scanfix.py); each one is listed.
    renumbered: dict[str, tuple[str, str]] = {}
    if scanned and not per_building:
        seq = []
        for row in grid[h_idx + h_rows :]:
            texts = [c.text.lower() for c in row if isinstance(c.value, str)]
            if texts and _norm(texts[0]).startswith("summary"):
                break
            uc = _get(row, cols, "unit")
            if uc is None or uc.is_empty or any(_norm(t).startswith(TOTAL_WORDS) for t in texts):
                continue
            if scanfix._UNIT_TEXT.fullmatch(uc.text.strip()) and scanfix.page_digits(uc.text):
                seq.append((uc.ref, uc.text))
        renumbered = scanfix.renumber_units(seq)
        if renumbered:
            shown = [f"'{was}' read as Unit {new}" for new, was in list(renumbered.values())[:8]]
            flags.append(Flag("warning", "rent_roll", f"On this scan, {len(renumbered)} unit number(s) were misread out of the report's order and renumbered "
                              f"from the units around them: {', '.join(shown)}{' and more' if len(renumbered) > 8 else ''}. Each is the only number that "
                              "fits the order and is one character from the page. Check them against the scan.", next(iter(renumbered))))
    for row in grid[h_idx + h_rows :]:
        unit_cell = _get(row, cols, "unit")
        texts = [c.text.lower() for c in row if isinstance(c.value, str)]
        if texts and _norm(texts[0]).startswith("summary"):
            flags.append(Flag("info", "rent_roll", "Stopped reading units at the file's summary block.", next(c.ref for c in row if isinstance(c.value, str))))
            break
        # Subtotal rows named after a floorplan or building ("Oak Subtotal", "Building A Total").
        subtotal = any(_norm(t).endswith("subtotal") for t in texts) or bool(
            unit_cell is not None and isinstance(unit_cell.value, str) and _norm(unit_cell.text).endswith(" total")
            and not _norm(unit_cell.text).startswith(("total", "grand total", "property total", "report total"))
        )
        if any(t.startswith(TOTAL_WORDS) or _norm(t) in PROPERTY_TOTAL_LABELS for t in texts) or subtotal:
            code_cell, amt_cell = _get(row, cols, "charge_code"), _get(row, cols, "charge_amount")
            if (multi_charge and units and not in_future and not after_future_row and (unit_cell is None or unit_cell.is_empty)
                    and code_cell is not None and _norm(code_cell.text) == "total" and amt_cell is not None and not amt_cell.is_empty):
                charge_totals[units[-1].unit] = amt_cell  # the unit's own "Total" charge line, tied out below
                continue
            # Only a total row holds property totals; an average or summary row does not.
            if not subtotal and any(_norm(t) in PROPERTY_TOTAL_LABELS for t in texts):
                for f in ("market_rent", "rent"):
                    c = _get(row, cols, f)
                    if c is not None and c.number is not None:
                        printed.setdefault(f, []).append((c.number, c.ref, "total row"))
            continue
        if unit_cell is None or unit_cell.is_empty:
            st = _get(row, cols, "status")
            if st is not None and any(w in _norm(st.text) for w in FUTURE_WORDS) and read_status(st.text) == "unknown":
                after_future_row = True  # an applicant line under the unit: its charges aren't the unit's
                continue
            code_cell, amt_cell = _get(row, cols, "charge_code"), _get(row, cols, "charge_amount")
            if multi_charge and units and not in_future and not after_future_row and amt_cell is not None and _unreadable(amt_cell):
                flags.append(Flag("error", "rent_roll", f"Unit {units[-1].unit}: charge amount '{amt_cell.text}' couldn't be read as a number; it's left out of every total, so check this cell.", amt_cell.ref))
            if multi_charge and units and not in_future and not after_future_row and code_cell is not None and not code_cell.is_empty and amt_cell is not None and amt_cell.number is not None:
                _add_charge(units[-1], code_cell, amt_cell)
            continue
        uid = renumbered[unit_cell.ref][0] if unit_cell.ref in renumbered else unit_cell.text
        bldg_cell = _get(row, cols, "building")
        if per_building and bldg_cell is not None and not bldg_cell.is_empty:
            b = bldg_cell.text
            if not _norm(uid).startswith(_norm(b) + " "):  # "1-101" already names its building
                prefixed[f"{b}-{uid}"] = uid
                uid = f"{b}-{uid}"  # "2-101": Building 2, unit 101
        if _is_heading_row(row, cols, unit_cell):
            in_future = any(w in _norm(uid) for w in FUTURE_WORDS)
            flags.append(Flag("info", "rent_roll", f"Skipped a heading row, not a unit: '{uid}'." + (" Rows under it are future residents and aren't counted." if in_future else ""), unit_cell.ref))
            continue
        if in_future:
            skipped_future += 1
            continue
        row_status = _get(row, cols, "status")
        if row_status is not None and any(w in _norm(row_status.text) for w in FUTURE_WORDS) and read_status(row_status.text) == "unknown":
            skipped_future += 1
            after_future_row = True
            flags.append(Flag("info", "rent_roll", f"Unit {uid}: '{row_status.text}' row is a future resident or applicant, not counted as a unit.", row_status.ref))
            continue
        after_future_row = False
        if uid in seen:
            flags.append(Flag("error", "rent_roll", f"Unit {uid} appears more than once (also at {seen[uid]}). Only the first row is counted; check the file.", unit_cell.ref))
            continue
        seen[uid] = unit_cell.ref

        def num(f: str) -> tuple[float | None, str]:
            c = _get(row, cols, f)
            if c is None:
                return None, ""
            if _unreadable(c):
                flags.append(Flag("error", "rent_roll", f"Unit {uid}: {NUMBER_LABELS.get(f, f)} '{c.text}' couldn't be read as a number; it's left out of every total, so check this cell.", c.ref))
                unreadable_refs.add(c.ref)
            return c.number, c.ref

        sqft, sqft_ref = num("sqft")
        mkt, mkt_ref = num("market_rent")
        rent, rent_ref = num("rent")
        conc, conc_ref = num("concession")
        st_cell = _get(row, cols, "status")
        raw_status = st_cell.text if st_cell else ""
        tenant_cell = _get(row, cols, "tenant")
        tenant = tenant_cell.text if tenant_cell else ""
        ls_cell = _get(row, cols, "lease_start")
        le_cell = _get(row, cols, "lease_end")
        lease_start = _lease_date(ls_cell, "lease_start", serial_dates)
        lease_end = _lease_date(le_cell, "lease_end", serial_dates)
        if le_cell is not None and lease_end is None and not le_cell.is_empty and _norm(le_cell.text) not in MTM_WORDS:
            unreadable_dates.append(le_cell)

        if uid in unit_status:
            status = unit_status.pop(uid)
            flags.append(Flag("info", "rent_roll", f"Unit {uid}: status set to {status.replace('_', '-')} on the review screen (the file says '{raw_status or 'nothing'}').", st_cell.ref if st_cell else unit_cell.ref))
        elif st_cell is not None:
            status = read_status(raw_status)
            if status == "unknown" and scanned:
                status, near = _status_near(raw_status)
                if near:
                    ocr_statuses.append((uid, raw_status, near, st_cell.ref))
            if status == "unknown" and scanned and not raw_status.strip() and cols["status"] > 0:
                # A blank status on a scan, with a status word printed at the end of the cell to its left
                # ('980 §«=6— Occupied'): OCR ran the two columns together. The word is on the page; it's used, with a warning.
                left = row[cols["status"] - 1] if cols["status"] - 1 < len(row) else None
                m = re.search(r"(?:^|[^A-Za-z])([A-Za-z][A-Za-z -]{3,})$", left.text) if left is not None else None
                if m:
                    tail = m.group(1)
                    st2 = read_status(tail)
                    near = None
                    if st2 == "unknown":
                        st2, near = _status_near(tail)
                    if st2 != "unknown":
                        status = st2
                        flags.append(Flag("warning", "rent_roll", f"Unit {uid}: the status column is blank on the scan, but '{left.text}' "
                                          f"ends in a status word, so the two columns were read together; counted as '{near or tail}'. Check it against the scan.", left.ref))
            if status == "unknown":
                flags.append(Flag("warning", "rent_roll", f"Unit {uid}: status '{raw_status}' not recognized; not counted as occupied.", st_cell.ref if st_cell else unit_cell.ref))
        else:
            from_name = _status(tenant) if tenant else "unknown"
            if from_name in ("vacant", "non_revenue"):
                status = from_name
            else:
                status = "occupied" if (rent or 0) > 0 or (multi_charge and _row_rent_charge(row, cols, charge_words)) or tenant.lower() not in ("", "vacant") else "vacant"

        fp_cell = _get(row, cols, "floorplan")
        u = Unit(
            unit=uid,
            floorplan=fp_cell.text if fp_cell and fp_cell.text else "(none)",
            sqft=sqft,
            market_rent=mkt,
            rent=rent,
            status=status,
            raw_status=raw_status,
            tenant=tenant,
            lease_start=lease_start,
            lease_end=lease_end,
            row_ref=unit_cell.ref,
            refs={"market_rent": mkt_ref, "rent": rent_ref, "sqft": sqft_ref,
                  "lease_start": ls_cell.ref if ls_cell is not None else "", "lease_end": le_cell.ref if le_cell is not None else ""},
            month_to_month=bool(le_cell and lease_end is None and _norm(le_cell.text) in MTM_WORDS),
        )
        u.charge_words = charge_words
        units.append(u)
        u.lease_state = _lease_state(raw_status, status)
        _read_beds(u, row, cols, fp_cell, flags)
        prior, prior_ref = num("prior_rent")
        if prior:
            u.prior_rent, u.prior_rent_ref = prior, prior_ref
        _read_lease_kind(u, row, cols, serial_dates, kind_unknown)
        _read_finish(u, row, cols, finish_unknown)
        if conc:
            u.concession, u.concession_ref = abs(conc), conc_ref
            conc_signs.add(conc > 0)
        bal_cell = _get(row, cols, "balance")
        if bal_cell is not None and not bal_cell.is_empty:
            if _unreadable(bal_cell):
                flags.append(Flag("warning", "rent_roll", f"Unit {uid}: balance '{bal_cell.text}' couldn't be read as a number; left out of the balance totals.", bal_cell.ref))
            else:
                u.balance, u.balance_ref = bal_cell.number, bal_cell.ref
        sub_cell = _get(row, cols, "subsidy")
        if sub_cell is not None:
            kind = _read_subsidy_cell(sub_cell)
            if kind == "subsidized":
                u.subsidy, u.subsidy_ref = f"{columns['subsidy']}: {sub_cell.text}", sub_cell.ref
            elif kind == "unknown":
                flags.append(Flag("warning", "rent_roll", f"Unit {uid}: '{sub_cell.text}' in the {columns['subsidy']} column isn't a program or market-rate word we know; not counted as subsidized. Check it.", sub_cell.ref))
        if not u.subsidy and st_cell is not None and _subsidy_word(raw_status):
            u.subsidy, u.subsidy_ref = f"Status: {raw_status}", st_cell.ref
        if multi_charge:
            code_cell, amt_cell = _get(row, cols, "charge_code"), _get(row, cols, "charge_amount")
            if amt_cell is not None and _unreadable(amt_cell):
                flags.append(Flag("error", "rent_roll", f"Unit {uid}: charge amount '{amt_cell.text}' couldn't be read as a number; it's left out of every total, so check this cell.", amt_cell.ref))
            if code_cell is not None and not code_cell.is_empty and amt_cell is not None and amt_cell.number is not None:
                _add_charge(u, code_cell, amt_cell)

        if multi_charge:
            continue  # rent and rent checks are finished after all charge rows are read
        if "market_rent" in cols and mkt is None and mkt_ref not in unreadable_refs:
            flags.append(Flag("warning", "rent_roll", f"Unit {uid}: market rent missing.", mkt_ref or unit_cell.ref))
        if status == "occupied" and "rent" in cols and not rent and rent_ref not in unreadable_refs:
            flags.append(Flag("warning", "rent_roll", f"Unit {uid}: occupied but in-place rent is blank or zero.", rent_ref or unit_cell.ref))
        far = bool(status == "occupied" and mkt and rent and (rent > hi * mkt or rent < lo * mkt))
        if far and u.subsidized:
            flags.append(Flag("warning", "rent_roll", f"Unit {uid}: subsidized ({u.subsidy}); in-place rent {rent:,.0f} is far from market {mkt:,.0f} (outside {lo:g}x to {hi:g}x). The rent column may show only the resident's share; check the subsidy (HAP) portion.", rent_ref))
        elif far:
            flags.append(Flag("warning", "rent_roll", f"Unit {uid}: in-place rent {rent:,.0f} is far from market {mkt:,.0f} (outside {lo:g}x to {hi:g}x); check for a typo.", rent_ref))

    for k in unit_status:  # a hand-set status for a unit that isn't in this file
        flags.append(Flag("warning", "rent_roll", f"A status was set for unit {k} on the review screen, but this rent roll has no unit {k}; ignored."))
    if skipped_future:
        flags.append(Flag("info", "rent_roll", f"{skipped_future} future resident / applicant row(s) not counted as units."))
    if multi_charge:
        tol = getattr(grid, "tie_tolerance", 1.0)
        off = []
        charge_fixes: list[tuple[str, str, str, float, str]] = []  # (unit, code, as read, value, ref)
        page_text = {c.ref: c.text for row in grid for c in row} if scanned else {}
        for u in units:
            tc = charge_totals.get(u.unit)
            if tc is None:
                continue
            got = sum(a for _, a, _ in u.charges)
            if tc.number is None:
                off.append((u.unit, f"its charges total '{tc.text}' couldn't be read", tc.ref))
            elif abs(tc.number - got) > tol:
                fix = _scan_charge_fix(u, tc, got, page_text) if scanned else None
                if fix:
                    charge_fixes.append(fix)
                    continue
                off.append((u.unit, f"its charges add up to {got:,.2f} but its Total line says {tc.number:,.2f}", tc.ref))
        if scanned and off and hasattr(grid, "read_again"):
            off = _scan_charge_second_looks(grid, units, charge_totals, off, charge_fixes, page_text, tol)
        if charge_fixes:
            shown = "; ".join(f"Unit {uid} {code} read as '{was}' is {v:,.2f}" for uid, code, was, v, _ in charge_fixes[:6])
            again = any(code.endswith("(read again)") for _, code, _, _, _ in charge_fixes)
            flags.append(Flag("warning", "rent_roll", f"On this scan, {len(charge_fixes)} charge(s) were misread and corrected from the unit's own Total "
                              f"line: {shown}{' and more' if len(charge_fixes) > 6 else ''}. Each is the only charge one character from the page that "
                              "makes its unit's Total tie" + (", or (read again) the only set of values OCR read on a second look at the same spot that does" if again else "")
                              + "; where two could, nothing was changed and the unit stays an error.", charge_fixes[0][4]))
        for uid, why, ref in off[:20]:
            flags.append(Flag("error", "rent_roll", f"Unit {uid}: {why}. A charge (rent included) may be misread or missing; check this unit.", ref))
        if len(off) > 20:
            flags.append(Flag("error", "rent_roll", f"{len(off) - 20} more unit(s) whose charges don't add up to their Total line: "
                              f"{', '.join('Unit ' + u + ':' for u, _, _ in off[20:])[:-1].replace(':', '')}. Check each one.", off[20][2]))
        hap_units = []
        respelled: list[tuple[str, str, str]] = []  # (unit, code as read, ref): scan misreads of "rent"
        for u in units:
            if scanned and u.charges and not any(charge_kind(c, charge_words) in ("rent", "subsidy") for c, _, _ in u.charges):
                # OCR reads "rent" as "rem", "ren" or "tent". Only the unit's first charge, only its biggest one, and only
                # a near-spelling of "rent": then it's rent, and every one is listed. Anything else stays unread.
                c0, a0, r0 = u.charges[0]
                if (a0 or 0) > 0 and a0 == max(a or 0 for _, a, _ in u.charges) and len(_norm(c0)) <= 6 and \
                        difflib.SequenceMatcher(None, _norm(c0), "rent").ratio() >= 0.5:
                    u.charges[0] = ("rent", a0, r0)
                    respelled.append((u.unit, c0, r0))
            sub_charges = [(c, ref) for c, _, ref in u.charges if charge_kind(c, charge_words) == "subsidy"]
            if sub_charges:
                hap_units.append(u.unit)
                if not u.subsidy:
                    u.subsidy, u.subsidy_ref = f"Charge code: {sub_charges[0][0]}", sub_charges[0][1]
            rent_charges = [a for c, a, _ in u.charges if charge_kind(c, charge_words) in ("rent", "subsidy")]
            u.rent = sum(rent_charges) if rent_charges else None
            conc_charges = [(a, ref) for c, a, ref in u.charges if charge_kind(c, charge_words) == "concession"]
            if conc_charges and sum(a for a, _ in conc_charges):
                u.concession, u.concession_ref = abs(sum(a for a, _ in conc_charges)), conc_charges[0][1]
            if u.charges:
                u.refs["rent"] = u.charges[0][2]
            if "market_rent" in cols and u.market_rent is None:
                flags.append(Flag("warning", "rent_roll", f"Unit {u.unit}: market rent missing.", u.row_ref))
            if u.status == "occupied" and not u.rent:
                flags.append(Flag("error" if scanned else "warning", "rent_roll", f"Unit {u.unit}: occupied but no rent charge found (codes seen: {', '.join(c for c, _, _ in u.charges) or 'none'}).", u.row_ref))
        if respelled:
            flags.append(Flag("warning", "rent_roll", f"On this scan, {len(respelled)} unit(s) had a first charge code that reads like 'rent' misspelled, "
                              f"counted as rent: {', '.join(f'Unit {u} ({c!r})' for u, c, _ in respelled[:12])}"
                              f"{f' and {len(respelled) - 12} more' if len(respelled) > 12 else ''}. Check them against the report.", respelled[0][2]))
        if hap_units:
            flags.append(Flag("info", "rent_roll", f"Housing-program charges (HAP / subsidy codes) counted as rent, added to the resident's rent charge, on {len(hap_units)} unit(s): {', '.join(hap_units)}."))
        conc_codes = sorted({_norm(c) for u in units for c, _, _ in u.charges if charge_kind(c, charge_words) == "concession"})
        if conc_codes:
            flags.append(Flag("info", "rent_roll", f"Charge codes read as concessions (a discount off rent, not rent and not other charges): {', '.join(conc_codes)}."))
        other_codes = sorted({_norm(c) for u in units for c, _, _ in u.charges if charge_kind(c, charge_words) == "other"})
        if other_codes:
            flags.append(Flag("info", "rent_roll", f"Charge codes counted as other charges, not rent: {', '.join(other_codes)}. If one of these is base rent, say so in a mapping file (oyu --export-mapping) with a row like charge,{other_codes[0]},rent."))
    _concession_flags(units, cols, columns, header_row, conc_signs, flags)
    if finish_unknown:
        c = finish_unknown[0]
        vals = sorted({x.text for x in finish_unknown})
        flags.append(Flag("info", "rent_roll", f"'{columns['finish']}' values that say neither renovated nor classic: {', '.join(vals[:8])}. "
                          "Those units are left unmarked; type Renovated or Classic in the Finish column of the Rent Roll tab.", c.ref))
    if kind_unknown:
        c = kind_unknown[0]
        vals = sorted({x.text for x in kind_unknown})
        flags.append(Flag("info", "rent_roll", f"'{columns['lease_type']}' values that say neither new nor renewal: {', '.join(vals[:8])}. "
                          "Those leases fall back to the move-in date, or stay unsplit.", c.ref))
    if "status" not in cols:
        flags.append(Flag("warning", "rent_roll", "No status column: occupancy inferred from rent > 0 or a tenant name."))
    if not units:
        raise ValueError("Found the header row but no unit rows under it.")
    if prefixed:
        flags.append(Flag("info", "rent_roll", f"Units are numbered per building ({columns['building']} column), so each unit is named building-unit, e.g. '{next(u.unit for u in units if u.unit in prefixed)}'.", header_row[cols['building']].ref))

    # A lease past its end date that is billed a month-to-month fee ("mtmfee", "MTM Premium") is month-to-month by the
    # file's own charges, not an unbilled holdover. Only a charge code that says MTM counts; nothing is inferred from rent.
    mtm_fee: list[tuple[Unit, str]] = []
    for u in units:
        if u.month_to_month or u.status != "occupied" or u.lease_end is None or u.lease_end >= as_of:
            continue
        hit = next((ref for code, amt, ref in u.charges if (amt or 0) > 0 and _is_mtm_code(code)), None)
        if hit:
            u.month_to_month = True
            mtm_fee.append((u, hit))
    if mtm_fee:
        codes = sorted({c for u, _ in mtm_fee for c, a, _r in u.charges if (a or 0) > 0 and _is_mtm_code(c)})
        flags.append(Flag("info", "rent_roll", f"{len(mtm_fee)} lease(s) past their end date are billed a month-to-month fee ({', '.join(codes)}), "
                          "so they count as month-to-month, not holdover.", mtm_fee[0][1]))

    if scanned and len(units) >= 20:
        # A scanned rent roll sorted by unit number: a number that breaks the order was probably misread, and that
        # row's numbers may sit under the wrong unit. Name both units; nothing is renamed.
        nums = [int(d) if (d := re.sub(r"\D", "", u.unit)) else None for u in units]
        pairs = [(a, b) for a, b in zip(nums, nums[1:]) if a is not None and b is not None]
        if pairs and sum(a < b for a, b in pairs) >= 0.9 * len(pairs):
            for prev, cur, n0, n1 in zip(units, units[1:], nums, nums[1:]):
                if n0 is not None and n1 is not None and n1 <= n0:
                    flags.append(Flag("error", "rent_roll", f"Unit {prev.unit} comes before Unit {cur.unit} on this scan, out of the report's order. "
                                      "One of the unit numbers may be misread, so its row may sit under the wrong unit: check both.", cur.row_ref))

    if scanned:
        # Market rent is set per floorplan, so on a scan a market rent no other unit of its floorplan shows twice is
        # probably a misread digit (1,525 read as 3,525). Flagged, never changed: the page is the only source.
        by_plan: dict[str, list[Unit]] = defaultdict(list)
        for u in units:
            if u.floorplan and u.market_rent:
                by_plan[_scan_plan_key(u.floorplan)].append(u)
        odd_mkt = []
        for plan, us in by_plan.items():
            if len(us) < 4:
                continue
            counts = Counter(u.market_rent for u in us)
            for u in us:
                others = {v for v, n in counts.items() if n - (v == u.market_rent) >= 2}
                if others and u.market_rent not in others:
                    odd_mkt.append((u, u.floorplan, sorted(others)))
        if odd_mkt:
            shown = "; ".join(f"Unit {u.unit} {u.market_rent:,.0f} ({plan}: others show {' / '.join(f'{v:,.0f}' for v in vs[:3])})" for u, plan, vs in odd_mkt[:6])
            flags.append(Flag("warning", "rent_roll", f"On this scan, {len(odd_mkt)} market rent(s) match no other unit of the same floorplan, so a digit "
                              f"may be misread: {shown}{'; also Units ' + ', '.join(u.unit for u, _, _ in odd_mkt[6:]) if len(odd_mkt) > 6 else ''}. Check them against the scan; they're counted as read.",
                              odd_mkt[0][0].refs.get("market_rent") or odd_mkt[0][0].row_ref))

    first_ref, last_ref = units[0].row_ref, units[-1].row_ref
    span = f"{len(units)} unit rows, {first_ref} to {last_ref}"
    occ = [u for u in units if u.status == "occupied"]
    vac = [u for u in units if u.status == "vacant"]
    nonrev = [u for u in units if u.status == "non_revenue"]
    unknown = [u for u in units if u.status == "unknown"]
    total = len(units)
    m = result.metrics
    m.append(Metric("Total units", total, f"Count of {span}"))
    m.append(Metric("Occupied units", len(occ), "Units whose status reads occupied, current, notice or similar"))
    m.append(Metric("Vacant units", len(vac), "Units whose status reads vacant"))
    if nonrev:
        m.append(Metric("Non-revenue units (model/down)", len(nonrev), "Model, down, admin or employee units"))
    if unknown:
        m.append(Metric("Units with unrecognized status", len(unknown), "See Flags"))
    m.append(Metric("Physical occupancy", len(occ) / total, "Occupied units / total units"))
    agency = current()["agency_min_physical_occupancy"]
    if agency is not None and round(len(occ) / total, 6) < agency:
        flags.append(Flag("info", "rent_roll", f"Physical occupancy is {len(occ) / total:.1%}, under the {agency:.0%} Fannie Mae requires for a DUS loan "
                          "(Guide Part II, 107.01; it must hold for the 3 months before commitment too). Fannie counts only residents who have moved in "
                          "and started paying, so its number can only be lower than this one. Agency debt may not be available yet."))

    sq = [u.sqft for u in units if u.sqft]
    if sq:
        m.append(Metric("Total rentable sq ft", sum(sq), f"Sum of sq ft column ({columns.get('sqft')}), {len(sq)} units"))
        m.append(Metric("Average unit size (sq ft)", sum(sq) / len(sq), "Total sq ft / units with a size"))

    mk = [u for u in units if u.market_rent is not None]
    if mk:
        total_mkt = sum(u.market_rent for u in mk)
        m.append(Metric("Market rent, all units (monthly)", total_mkt, f"Sum of '{columns.get('market_rent')}' over {len(mk)} units"))
        m.append(Metric("Market rent, all units (annual GPR)", total_mkt * 12, "Monthly market rent x 12"))
        m.append(Metric("Average market rent", total_mkt / len(mk), "Monthly market rent / units with a market rent"))

    _tie_out(printed, units, occ, vac, flags, getattr(grid, "tie_tolerance", 1.0))

    paid = [u for u in occ if u.rent]
    if paid:
        total_rent = sum(u.rent for u in paid)
        how = (f"Sum of '{columns['rent']}'" if columns.get("rent")  # a rent roll with lease charges has no rent column
               else f"Sum of rent charges ('{columns.get('charge_amount')}' on rows coded rent)")
        m.append(Metric("In-place rent, occupied units (monthly)", total_rent, f"{how} over {len(paid)} occupied units"))
        m.append(Metric("Average in-place rent (occupied)", total_rent / len(paid), "In-place rent / occupied units with rent"))
        both = [u for u in paid if u.market_rent]
        if both:
            ltl = sum(u.market_rent - u.rent for u in both)
            mkt_both = sum(u.market_rent for u in both)
            m.append(Metric("Loss-to-lease (monthly)", ltl, f"Sum of market minus in-place rent over {len(both)} occupied units"))
            m.append(Metric("Loss-to-lease %", ltl / mkt_both if mkt_both else None, "Loss-to-lease / market rent of those same units"))
        if mk:
            m.append(Metric("Economic occupancy (rent roll)", total_rent / sum(u.market_rent for u in mk), "In-place rent of occupied units / market rent of all units"))
        if "concession" in cols or any(u.concession for u in paid):
            given = [u for u in paid if u.concession]
            conc = sum(u.concession for u in given)
            where = f"'{columns['concession']}' column" if "concession" in cols else "concession charge codes"
            m.append(Metric(CONC["count"], len(given), f"Occupied units with rent and a concession in the {where}"))
            m.append(Metric(CONC["total"], conc, f"Sum of the {where} over {len(given)} occupied units with rent, read as monthly"))
            m.append(Metric(CONC["effective"], total_rent - conc, "In-place rent of occupied units less their monthly concessions"))
            m.append(Metric(CONC["avg_effective"], (total_rent - conc) / len(paid), "Effective rent / occupied units with rent"))
            m.append(Metric(CONC["pct"], conc / total_rent, "Monthly concessions / in-place rent of occupied units"))
    if any(u.charges for u in units) and occ:
        other = sum(u.other_charges for u in occ)
        m.append(Metric(CONC["other"], other, f"Sum of charges that aren't rent, subsidy or concession codes, over {len(occ)} occupied units"))
        m.append(Metric(CONC["other_per_unit"], other / len(occ), "Other monthly charges / occupied units"))

    _subsidy_metrics(units, occ, m, flags)
    _leasing_metrics(units, occ, vac, cols, columns, as_of, m, flags)
    if "lease_start" in cols or "lease_end" in cols:
        bad = _lease_date_checks(units, as_of, flags)
        m.append(Metric(DATE_CHECK_METRIC, len(bad), "Units whose lease dates fail a check on the Flags tab (end on or before start, typo years, "
                        f"a lease over {int(current()['rr_max_lease_months'])} months, move-in after lease start, a vacant unit with a current resident)"))

    # Unit mix
    groups: dict[str, list[Unit]] = defaultdict(list)
    for u in units:
        groups[u.floorplan].append(u)
    unit_mix = []
    for fp, us in sorted(groups.items()):
        o = [u for u in us if u.status == "occupied"]
        s = [u.sqft for u in us if u.sqft]
        mr = [u.market_rent for u in us if u.market_rent is not None]
        ip = [u.rent for u in o if u.rent]
        unit_mix.append({
            "Floorplan": fp,
            "Units": len(us),
            "Occupied": len(o),
            "Occupancy": len(o) / len(us),
            "Avg sq ft": sum(s) / len(s) if s else None,
            "Avg market rent": sum(mr) / len(mr) if mr else None,
            "Avg in-place rent (occupied)": sum(ip) / len(ip) if ip else None,
        })
        if any(u.subsidized for u in units):
            unit_mix[-1]["Subsidized units"] = sum(u.subsidized for u in us)

    for field, cells in serial_dates.items():
        c = cells[0]
        flags.append(Flag("info", "rent_roll", f"{len(cells)} '{FIELD_NAMES[field]}' value(s) are Excel date numbers, read as dates (e.g. {c.text} = {excel_serial_date(c.value).isoformat()}).", c.ref))
    if ocr_statuses:
        uid, raw, near, ref = ocr_statuses[0]
        flags.append(Flag("warning", "rent_roll", f"{len(ocr_statuses)} unit status(es) on the scan aren't spelled like any status, but are one or two letters "
                          f"off one (first: unit {uid} '{raw}', read as '{near}'). They're counted that way; check them against the scan, and fix any "
                          "on the review screen.", ref))
    if unreadable_dates:
        c = unreadable_dates[0]
        flags.append(Flag("warning", "rent_roll", f"{len(unreadable_dates)} lease end value(s) couldn't be read as dates (e.g. '{c.text}'); those leases are left out of the expiration schedule.", c.ref))

    # Lease expirations, next 12 months from as_of
    expirations = []
    if "lease_end" in cols:
        buckets: dict[str, list[Unit]] = defaultdict(list)
        for u in occ:
            buckets[_expiration_bucket(u, as_of)].append(u)

        def row(period: str, key: str) -> dict:
            us = buckets.get(key, [])
            return {"Period": period, "Leases": len(us), "Rent": sum(u.rent or 0 for u in us)}

        mtm_rows = row("Expired / month-to-month", "mtm")
        mtm_rows["Month-to-month"] = sum(u.month_to_month for u in buckets.get("mtm", []))
        mtm_rows["Holdover"] = mtm_rows["Leases"] - mtm_rows["Month-to-month"]
        mtm_rows["Month-to-month rent"] = sum(u.rent or 0 for u in buckets.get("mtm", []) if u.month_to_month)
        mtm_rows["Holdover rent"] = mtm_rows["Rent"] - mtm_rows["Month-to-month rent"]
        expirations.append(mtm_rows)
        y, mo = as_of.year, as_of.month
        for _ in range(12):
            key = f"{y}-{mo:02d}"
            expirations.append(row(key, key))
            mo += 1
            if mo > 12:
                y, mo = y + 1, 1
        expirations.append(row("12+ months", "12+ months"))
        no_date = len(buckets.get("none", []))
        if no_date:
            expirations.append(row("No lease end date", "none"))
            flags.append(Flag("warning", "rent_roll", f"{no_date} occupied units have no lease end date."))
        paid_rent = sum(u.rent for u in occ if u.rent)
        soon = [u for k, us in buckets.items() if re.fullmatch(r"\d{4}-\d{2}", k) for u in us]
        held = buckets.get("mtm", [])
        m.append(Metric(EXP["count"], len(soon), f"Occupied leases ending from the as-of date ({as_of.isoformat()}) through the end of the 12th month, not month-to-month"))
        if paid_rent:
            m.append(Metric(EXP["rent"], sum(u.rent or 0 for u in soon), "In-place rent of those leases"))
            m.append(Metric(EXP["pct"], sum(u.rent or 0 for u in soon) / paid_rent, "That rent / in-place rent of occupied units"))
            m.append(Metric(EXP["mtm_pct"], sum(u.rent or 0 for u in held) / paid_rent,
                            "In-place rent of month-to-month leases and leases past their end date / in-place rent of occupied units"))

    bed_mix: list[dict] = []
    known = [u for u in units if u.beds is not None]
    if known:
        bed_mix = _bed_mix(units)
        src = f"the '{columns['beds']}' column" if "beds" in cols else f"the '{columns.get('floorplan', 'floorplan')}' names (e.g. '{known[0].floorplan}')"
        flags.append(Flag("info", "rent_roll", f"Bedroom counts read from {src} for {len(known)} of {len(units)} units.", known[0].beds_ref))
        if len(known) < len(units):
            miss = [u for u in units if u.beds is None]
            flags.append(Flag("info", "rent_roll", f"{len(miss)} unit(s) don't show a bedroom count (e.g. floorplan '{miss[0].floorplan}'); they're under 'Not shown' in the bedroom mix.", miss[0].row_ref))
        if len(known) == len(units):
            m.append(Metric("Total bedrooms", sum(u.beds for u in units), "Sum of bedrooms over all units (studio = 0)"))
            if mk and (beds := sum(max(u.beds, 1) for u in mk)):
                m.append(Metric("Average market rent per bedroom", total_mkt / beds, "Market rent of all units / their bedrooms (a studio counts as 1)"))
    elif "floorplan" in cols:
        flags.append(Flag("info", "rent_roll", "No bedroom count in the floorplan names or a beds column, so there's no bedroom mix. The floorplan mix is still on the Unit Mix tab."))

    return RentRoll(units, columns, grid[h_idx][0].ref if grid[h_idx] else "", result, unit_mix, expirations, as_of, as_of_source,
                    find_property_name(grid, h_idx), bed_mix, [(c.text, c.ref, {i: f for f, i in cols.items()}.get(n)) for n, c in enumerate(header_row) if c.text])
