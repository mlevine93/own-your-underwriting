"""Scrub a rent roll or T-12 before sharing it: personal details out, every number left exactly as it was.

    oyu-scrub rent-roll.xlsx t12.xlsx            -> "rent-roll (scrubbed).xlsx", "t12 (scrubbed).xlsx"
    oyu-scrub rent-roll.xlsx --property "Maple Court" --property "123 Main St"

Plain rules, no AI, all on this computer:
- Columns headed like a person (resident, tenant, name, lessee, occupant, guarantor, email, phone, contact,
  address, notes, resident or lease ID, vehicle, SSN, date of birth): each value becomes a stand-in
  ("Resident 001", "resident001@example.com", "555-0100"). The same value always gets the same stand-in, across
  every file in one run, so roommates and one-row-per-charge layouts still line up. Status words sitting in a
  name column ("VACANT", "MODEL", "DOWN UNIT") are kept, because the parser reads them.
- Anywhere else in the file: email addresses, phone numbers and SSN-shaped numbers are replaced.
- The property name (read from the title rows, plus any --property text you give) becomes "Sample Property".
- File properties (author, company), cell comments, links and page headers/footers are removed.
- Numbers, dates, unit numbers, floorplans, statuses, charge codes and T-12 line names are not touched.

Shape-only mode (--shape-only), for sending a file to someone outside your firm (the "worst export" bounty): on top
of the above, every dollar amount is multiplied by one hidden random factor (0.6 to 0.9 or 1.1 to 1.4, never shown or
saved) and unit numbers become stand-ins ("U001"). The layout stays exactly as it was: header rows, merged cells,
subtotal rows, codes, column order, dates, square feet, bedrooms and counts. Because every dollar moves by the same
factor, the file's own totals still tie, so what breaks the parser on your file breaks it on the copy too.

Then it re-reads the scrubbed file and checks every number the tool computes (units, rents, occupancy, NOI ...)
against the original (in shape-only mode: counts, square feet and percentages unchanged, every dollar figure moved
by the same factor). If anything is off, it says so: don't share that file. It can't know every way a file can
hold a name (a vendor in a T-12 line, a name typed into a unit column), so open the file and look before sending.
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from .readers import parse_date, parse_number
from .rentroll import NON_REVENUE_WORDS, OCCUPIED_WORDS, VACANT_PHRASES, VACANT_WORDS

STAND_IN_PROPERTY = "Sample Property"

# Header words that mark a column of personal details, and what kind of stand-in it gets.
PERSONAL_HEADERS: list[tuple[str, str]] = [
    ("e mail", "email"), ("email", "email"),
    ("phone", "phone"), ("mobile", "phone"), ("cell", "phone"), ("telephone", "phone"), ("fax", "phone"),
    ("ssn", "id"), ("social security", "id"), ("date of birth", "id"), ("dob", "id"), ("birth", "id"),
    ("resident id", "id"), ("tenant id", "id"), ("tenant code", "id"), ("resident code", "id"), ("tcode", "id"),
    ("t code", "id"), ("lease id", "id"), ("household", "id"), ("customer", "id"), ("vehicle", "id"),
    ("license", "id"), ("plate", "id"),
    ("resident", "name"), ("tenant", "name"), ("lessee", "name"), ("occupant", "name"), ("applicant", "name"),
    ("guarantor", "name"), ("cosigner", "name"), ("co signer", "name"), ("roommate", "name"), ("contact", "name"),
    ("name", "name"),
    ("address", "text"), ("forwarding", "text"), ("note", "text"), ("comment", "text"), ("memo", "text"),
    ("remark", "text"),
]
# A header that names one of these is about the unit or the books, not a person, even if it says "name".
NOT_PERSONAL = ("unit", "plan", "floor", "type", "charge", "account", "gl", "property", "building", "bldg", "category",
                "code desc", "description", "item", "line", "status", "market", "rent", "amount", "balance", "deposit",
                "date", "sq", "lease start", "lease end", "move", "expir")
# Except these, which are about a person even with a word above in them ("Resident ID", "Tenant Code").
ALWAYS_PERSONAL = ("resident", "tenant", "lessee", "occupant", "guarantor", "email", "e mail", "phone", "ssn")

EMAIL = re.compile(r"[A-Za-z0-9._%+'-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE = re.compile(r"(?<![\d$.,])(?:\+?1[\s.-]?)?\(?\d{3}\)?[\s.-]\d{3}[\s.-]\d{4}(?![\d.,])")
SSN = re.compile(r"(?<!\d)\d{3}-\d{2}-\d{4}(?!\d)")
# Words that can stand alone in a name column and mean a status, not a person. Kept as they are.
_STATUS_VOCAB = {w for w in (*VACANT_WORDS, *OCCUPIED_WORDS, *NON_REVENUE_WORDS) if len(w) > 1} | {
    "unit", "apt", "apartment", "ready", "make", "not", "rented", "unrented", "leased", "pre", "on", "hold", "vacancy"}


def _norm(s: str) -> str:
    return " ".join(re.sub(r"[^a-z0-9]+", " ", s.lower()).split())


def personal_kind(header: str) -> str | None:
    """'name', 'email', 'phone', 'id' or 'text' when a header marks personal details, else None."""
    h = _norm(header)
    if not h or len(h) > 40:
        return None
    for word, kind in PERSONAL_HEADERS:
        if re.search(rf"\b{word}", h):
            if any(re.search(rf"\b{a}\b", h) for a in ALWAYS_PERSONAL) or not any(re.search(rf"\b{n}", h) for n in NOT_PERSONAL):
                return kind
            return None
    return None


def _value_like(v) -> bool:
    from datetime import date

    if isinstance(v, bool) or v is None:
        return False
    if isinstance(v, (int, float, date)):
        return True
    t = str(v).strip()
    return bool(t) and (parse_number(t) is not None or parse_date(t) is not None)


def _number_like(v) -> bool:
    from datetime import date

    if isinstance(v, bool) or v is None or isinstance(v, date):
        return False
    if isinstance(v, (int, float)):
        return True
    t = str(v).strip()
    return bool(t) and parse_number(t) is not None and parse_date(t) is None


def _is_status_text(v: str) -> bool:
    s = _norm(v)
    return bool(s) and (all(w in _STATUS_VOCAB for w in s.split()) or s in VACANT_PHRASES)


@dataclass
class StandIns:
    """Same value -> same stand-in, for every file in one run."""
    seen: dict[tuple[str, str], str] = field(default_factory=dict)
    counts: dict[str, int] = field(default_factory=dict)

    def get(self, kind: str, value: str) -> str:
        key = (kind, value.strip().lower())
        if key not in self.seen:
            n = self.counts[kind] = self.counts.get(kind, 0) + 1
            self.seen[key] = {
                "name": f"Resident {n:03d}", "email": f"resident{n:03d}@example.com", "phone": f"555-{100 + n % 9900:04d}",
                "id": f"ID-{n:05d}", "text": f"[removed {n:03d}]",
            }[kind]
        return self.seen[key]


@dataclass
class ScrubResult:
    name: str
    data: bytes
    notes: list[str]
    numbers_ok: bool | None  # None when the file couldn't be read as a rent roll or T-12 before scrubbing
    kept_text_columns: list[str]


def _scrub_text(v: str, props: list[str], stand: StandIns, tally: dict[str, int]) -> str:
    out = v
    for p in props:
        out, n = re.subn(re.escape(p), STAND_IN_PROPERTY, out, flags=re.IGNORECASE)
        tally["property"] += n
    out, n = EMAIL.subn(lambda m: stand.get("email", m.group(0)), out)
    tally["email"] += n
    out, n = SSN.subn(lambda m: stand.get("id", m.group(0)), out)
    tally["id"] += n
    out, n = PHONE.subn(lambda m: stand.get("phone", m.group(0)), out)
    tally["phone"] += n
    return out


def _scrub_rows(rows: list[list], props: list[str], stand: StandIns, where: str, notes: list[str], kept: list[str]) -> list[list]:
    """rows: cell values (str/number/date/None). Returns new rows. Header rows are found as rows holding a personal
    header plus at least two other text cells; the columns they mark are scrubbed below them until the next header row."""
    tally = {"property": 0, "email": 0, "phone": 0, "id": 0}
    marked: dict[int, tuple[str, str]] = {}  # column -> (kind, header text)
    col_counts: dict[tuple[int, str], int] = {}
    out = []
    for r, row in enumerate(rows):
        texts = [(i, v) for i, v in enumerate(row) if isinstance(v, str) and v.strip()]
        hits = {i: personal_kind(v) for i, v in texts}
        hits = {i: k for i, k in hits.items() if k}
        # A header row holds no numbers or dates, typed or as text (a CSV row is all text: "1,350.00", "01/01/26").
        is_header = bool(hits) and len(texts) >= 3 and not any(_value_like(v) for v in row)
        new = list(row)
        if is_header:
            for i, k in hits.items():
                marked[i] = (k, str(row[i]).strip())
            for i, v in texts:
                if i not in hits and not any(_norm(str(v)) == _norm(h) for _, h in marked.values()):
                    label = str(v).strip()
                    if label not in kept and len(label) <= 40:
                        kept.append(label)
        else:
            for i, (kind, header) in marked.items():
                if i < len(row) and isinstance(row[i], str) and row[i].strip() and not _is_status_text(row[i]):
                    new[i] = stand.get(kind, row[i])
                    col_counts[(i, header)] = col_counts.get((i, header), 0) + 1
                elif i < len(row) and kind != "name" and isinstance(row[i], (int, float)) and not isinstance(row[i], bool):
                    new[i] = stand.get(kind, str(row[i]))  # numeric IDs and phone numbers stored as numbers
                    col_counts[(i, header)] = col_counts.get((i, header), 0) + 1
        new = [_scrub_text(v, props, stand, tally) if isinstance(v, str) and v else v for v in new]
        out.append(new)
    for (i, header), n in sorted(col_counts.items()):
        notes.append(f"{where}: column '{header}': {n} value(s) replaced with stand-ins")
    labels = {"property": "property name", "email": "email address(es)", "phone": "phone number(s)", "id": "SSN-shaped number(s)"}
    for k, n in tally.items():
        if n:
            notes.append(f"{where}: {n} {labels[k]} replaced elsewhere in the sheet")
    return out


# ---- shape-only mode ----------------------------------------------------------------------------------------------
# A column whose header names one of these holds dollars, whatever else it says ("Rent / SF" is still money).
DOLLAR_WORDS = ("rent", "amount", "amt", "charge", "balance", "deposit", "concession", "price", "fee", "income", "expense",
                "budget", "actual", "subsidy", "hap", "payment", "paid", "owed", "delinquen", "prepaid", "credit", "debit")
# Otherwise one of these means the numbers under it are not money: they stay as they are.
NOT_DOLLAR_WORDS = ("unit", "apt", "apartment", "bldg", "building", "sq", "sf", "sqft", "square", "feet", "ft", "area",
                    "size", "bed", "beds", "bedroom", "bedrooms", "bath", "baths", "br", "ba", "bd", "floor", "plan",
                    "type", "term", "months", "days", "year", "yr", "pct", "percent", "occupancy", "occ", "count",
                    "number", "no", "qty", "quantity", "units")
# Identifiers are never scaled, even next to a money word ("Charge Code", "GL Account").
ID_WORDS = ("code", "id", "account", "acct", "gl")
# A row labelled like one of these (a recap block, an occupancy line on a T-12) is counts or shares, not money.
COUNT_ROW = re.compile(r"occupancy|occupied units|vacant units|unit count|number of|# of|total units|units? (occupied|"
                       r"vacant|available|leased)|sq ?ft|square f|percent|exposure|^(occupied|vacant|leased|notice|units|"
                       r"model|down|available)$|%")
UNIT_HEADER = re.compile(r"^(unit|apt|apartment|bldg unit|building unit|unit no|unit number|unit num|apt no)$")
UNIT_VALUE = re.compile(r"^(?=.*\d)[A-Za-z0-9][A-Za-z0-9 ./-]{0,11}$")
SHAPE_LOW, SHAPE_HIGH = (0.6, 0.9), (1.1, 1.4)


def new_factor() -> float:
    """One hidden multiplier for every dollar in a run: 0.6-0.9 or 1.1-1.4, so it is never close to the real number."""
    import secrets

    r = secrets.SystemRandom()
    lo, hi = SHAPE_LOW if r.random() < 0.5 else SHAPE_HIGH
    return r.uniform(lo, hi)


def column_kind(header: str) -> str:
    """'unit', 'id', 'keep' or 'money' for a column header in shape-only mode. No header (a T-12's month columns)
    means money."""
    h = _norm(header)
    if not h:
        return "money"
    if UNIT_HEADER.match(h):
        return "unit"
    words = h.split()
    if any(w in ID_WORDS for w in words):
        return "id"
    if any(any(w.startswith(d) for d in DOLLAR_WORDS) for w in words):
        return "money"
    if "total" in words and not any(w in ("sq", "sf", "sqft", "square", "feet", "ft", "bed", "beds", "bedrooms", "units")
                                     for w in words):
        return "money"  # "12 Mo Total", "Total" column of a T-12
    if any(w in NOT_DOLLAR_WORDS for w in words) or "%" in header or "#" in header:
        return "keep"
    return "money"


_TEXT_NUMBER = re.compile(r"^(?P<open>\(?)(?P<sign>-?)(?P<cur>\$?)\s*(?P<num>\d[\d,]*(?:\.\d+)?|\.\d+)(?P<close>\)?)$")


def _scale_value(v, factor: float):
    """A number scaled and rounded to the cent; a number written as text keeps its look ($, commas, brackets)."""
    from datetime import date

    if isinstance(v, bool) or v is None or isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        return round(v * factor, 2) if v else v
    t = str(v).strip()
    m = _TEXT_NUMBER.match(t)
    if not m or parse_date(t) is not None or bool(m["open"]) != bool(m["close"]):
        return v
    raw = float(m["num"].replace(",", ""))
    if not raw:
        return v
    body = f"{raw * factor:,.2f}" if "," in m["num"] else f"{raw * factor:.2f}"
    return f"{m['open']}{m['sign']}{m['cur']}{body}{m['close']}"


def _unit_stand_in(v, stand: StandIns):
    if isinstance(v, bool) or v is None:
        return v
    t = str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()
    if not UNIT_VALUE.match(t) or _is_status_text(t) or re.search(r"total|subtotal|summary", t, re.I):
        return v
    key = ("unit", t.lower())
    if key not in stand.seen:
        n = stand.counts["unit"] = stand.counts.get("unit", 0) + 1
        stand.seen[key] = f"U{n:03d}"
    return stand.seen[key]


def _shape_rows(rows: list[list], factor: float, stand: StandIns, where: str, notes: list[str]) -> list[list]:
    """Scale every money cell by `factor` and swap unit numbers for stand-ins; everything else as it was. Header rows
    (3+ text cells, no numbers or dates) set the kind of each column below them until the next header row."""
    kinds: dict[int, str] = {}
    heads: dict[int, str] = {}
    scaled = units = 0
    prev_header = False
    out = []
    for row in rows:
        texts = [(i, v) for i, v in enumerate(row) if isinstance(v, str) and v.strip() and not _value_like(v)]
        # A header row: 2+ words and nothing that reads as a plain number (month dates are fine: a T-12's header).
        if len(texts) >= 2 and len([v for v in row if v not in (None, "")]) >= 3 and not any(_number_like(v) for v in row):
            if not prev_header:
                heads = {}
            for i, v in texts:  # a second header row right under the first adds to it ("Rent" over "Market")
                heads[i] = f"{heads.get(i, '')} {v}".strip()
            kinds = {i: column_kind(h) for i, h in heads.items()}
            prev_header = True
            out.append(list(row))
            continue
        prev_header = False
        label = " ".join(_norm(str(v)) + (" %" if "%" in str(v) else "") for _, v in texts if not _value_like(v))
        # A unit row is never a count row, even with "60% AMI" or "Occupied" in it.
        unit_row = any(k == "unit" and i < len(row) and _unit_stand_in(row[i], StandIns()) is not row[i] for i, k in kinds.items())
        count_row = not unit_row and bool(COUNT_ROW.search(label))
        new = list(row)
        for i, v in enumerate(row):
            kind = kinds.get(i, "money")
            if kind == "unit":
                nv = _unit_stand_in(v, stand)
                units += nv is not v
            elif kind == "money" and not count_row:
                nv = _scale_value(v, factor)
                scaled += nv is not v
            else:
                nv = v
            new[i] = nv
        out.append(new)
    if scaled:
        notes.append(f"{where}: {scaled} dollar amount(s) multiplied by the hidden factor")
    if units:
        notes.append(f"{where}: {units} unit number(s) replaced with stand-ins")
    return out


def _expect_scaled(metric: str) -> bool:
    """True when a metric is money (moves by the factor); False for counts, square feet and shares."""
    m = metric.split(": ", 1)[-1]
    if "%" in m:
        return False
    return not m.startswith(("Total units", "Occupied units", "Vacant units", "Non-revenue units", "Units ", "Leases ",
                             "Month-to-month leases", "Subsidized / affordable units", "Total bedrooms", "Total rentable",
                             "Average unit size", "Physical occupancy", "Economic occupancy", "Expense ratio",
                             "Exposure", "Leased", "Vacant units, pre-leased"))


def _numbers(data: bytes, name: str) -> tuple[str, dict[str, float], tuple[int, int]] | None:
    """('rent roll' or 'T-12', metric name -> value, (errors, warnings)) for a file, or None if it reads as neither."""
    from .pipeline import process

    is_t12 = bool(re.search(r"t[\s_-]?12|ttm|operating|statement|p\s?&\s?l", name.lower()))
    tries = [("T-12", "t12"), ("rent roll", "rent_roll")]
    for label, arg in (tries if is_t12 else tries[::-1]):
        try:
            rep = process(**{arg: (data, name)})
        except Exception:
            continue
        nums = {f"{sec}: {m.name}": round(float(m.value), 6) for sec, m in rep.metrics
                if isinstance(m.value, (int, float)) and not isinstance(m.value, bool)}
        if nums:
            flags = rep.flags
            return label, nums, (sum(f.severity == "error" for f in flags), sum(f.severity == "warning" for f in flags))
    return None


def property_names(data: bytes, name: str) -> list[str]:
    """Property names printed in the file's title rows (as the parser reads them)."""
    from .pipeline import process

    found = []
    for arg in ("rent_roll", "t12"):
        try:
            rep = process(**{arg: (data, name)})
        except Exception:
            continue
        for part in (rep.rent_roll, rep.t12):
            pn = getattr(part, "property_name", None) if part else None
            if pn and pn[0] not in found:
                found.append(pn[0])
    return found


def scrub_file(data: bytes, name: str, extra_names: list[str] | None = None, stand: StandIns | None = None,
               shape_only: bool = False, factor: float | None = None) -> ScrubResult:
    """Scrub one file. shape_only also scales every dollar by one hidden factor and swaps unit numbers (see top).
    factor is for tests; left out, a random one is drawn, and drawn again (up to 5 times) if cent rounding ever
    tips a printed total past the parser's $1 tie-out tolerance."""
    if not shape_only:
        return _scrub_once(data, name, extra_names, stand or StandIns(), None)
    tries = [factor] if factor is not None else [new_factor() for _ in range(5)]
    res = None
    for f in tries:
        trial = StandIns(dict((stand or StandIns()).seen), dict((stand or StandIns()).counts))
        res = _scrub_once(data, name, extra_names, trial, f)
        if res.numbers_ok is not False:
            break
    if stand is not None:
        stand.seen, stand.counts = trial.seen, trial.counts
    return res


def _scrub_once(data: bytes, name: str, extra_names: list[str] | None, stand: StandIns, factor: float | None) -> ScrubResult:
    suffix = Path(name).suffix.lower()
    notes: list[str] = []
    kept: list[str] = []
    props = [p for p in dict.fromkeys([*(extra_names or []), *property_names(data, name)]) if len(p.strip()) >= 3]
    props.sort(key=len, reverse=True)  # "Maple Court Apartments" before "Maple Court"
    if props:
        notes.append("Property name(s) replaced with '" + STAND_IN_PROPERTY + "': " + ", ".join(f"'{p}'" for p in props))

    if suffix == ".csv":
        text = None
        for enc in ("utf-8-sig", "cp1252"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError(f"{name}: couldn't read the text of this CSV.")
        rows = [list(r) for r in csv.reader(io.StringIO(text))]
        new = _scrub_rows(rows, props, stand, name, notes, kept)
        if factor is not None:
            new = _shape_rows(new, factor, stand, name, notes)
        buf = io.StringIO()
        csv.writer(buf, lineterminator="\r\n").writerows(new)
        out = buf.getvalue().encode("utf-8-sig" if text.startswith("﻿") or data.startswith(b"\xef\xbb\xbf") else "utf-8")
    elif suffix in (".xlsx", ".xlsm"):
        wb = load_workbook(io.BytesIO(data), keep_vba=suffix == ".xlsm")
        for ws in wb.worksheets:
            cells = [list(r) for r in ws.iter_rows()]
            rows = [[c.value for c in r] for r in cells]
            new = _scrub_rows(rows, props, stand, f"{name} [{ws.title}]", notes, kept)
            if factor is not None:
                new = _shape_rows(new, factor, stand, f"{name} [{ws.title}]", notes)
            for r_cells, r_new in zip(cells, new):
                for c, v in zip(r_cells, r_new):
                    if type(c).__name__ == "MergedCell":
                        continue
                    if c.value != v:
                        c.value = v
                    if c.comment is not None:
                        c.comment = None
                    if c.hyperlink is not None:
                        c.hyperlink = None
            for hf in (ws.oddHeader, ws.oddFooter, ws.evenHeader, ws.evenFooter, ws.firstHeader, ws.firstFooter):
                for part in (hf.left, hf.center, hf.right):
                    part.text = None
            if ws.title and any(p.lower() in ws.title.lower() for p in props):
                old = ws.title
                ws.title = re.sub("|".join(re.escape(p) for p in props), STAND_IN_PROPERTY, old, flags=re.IGNORECASE)[:31]
                notes.append(f"{name}: sheet '{old}' renamed '{ws.title}'")
        p = wb.properties
        for attr in ("creator", "lastModifiedBy", "title", "subject", "description", "keywords", "category", "identifier"):
            setattr(p, attr, None)
        p.creator = "Own Your Underwriting scrub"
        buf = io.BytesIO()
        wb.save(buf)
        out = buf.getvalue()
        out = _drop_app_props(out)
        notes.append(f"{name}: file properties (author, company), comments, links and page headers/footers removed")
    else:
        raise ValueError(f"{name}: scrub works on .xlsx and .csv files. For a PDF, export the report to Excel or CSV from the property-management system instead.")

    before, after = _numbers(data, name), _numbers(out, name)
    if before is None:
        ok = None
        notes.append(f"{name}: couldn't be read as a rent roll or T-12, so the numbers couldn't be checked before and after. Check them by eye.")
    else:
        label, b, b_flags = before
        a, a_flags = (after[1], after[2]) if after and after[0] == label else ({}, (10**6, 10**6))
        if factor is None:
            moved = [k for k in b if k not in a or abs(a[k] - b[k]) > 1e-6]
        else:
            # Money moves by the factor. Each scaled cell is rounded to the cent, so a sum can drift a little: allow
            # $1 or 1%, whichever is more (a misread column moves a figure by 10% or more: the factor is never
            # within 0.1 of 1). Counts and square feet can't move at all; a share of two dollar sums (loss-to-lease %)
            # only by that rounding: 0.02 points.
            def off(k: str) -> bool:
                if k not in a:
                    return True
                if _expect_scaled(k):
                    return abs(a[k] - b[k] * factor) > max(1.0, abs(b[k] * factor) * 0.01)
                return abs(a[k] - b[k]) > (1e-6 if float(b[k]).is_integer() else 2e-4)
            moved = [k for k in b if off(k)]
            if a_flags[0] > b_flags[0] or a_flags[1] > b_flags[1]:
                moved.append("a new error or warning from the parser")
        ok = not moved
        if ok and factor is None:
            notes.append(f"{name}: numbers check passed: all {len(b)} {label} numbers the tool computes are the same before and after")
        elif ok:
            notes.append(f"{name}: numbers check passed: all {len(b)} {label} numbers the tool computes match: counts, square feet "
                         "and percentages unchanged, every dollar figure moved by the same hidden factor, and no new flags")
        else:
            notes.append(f"{name}: NUMBERS CHECK FAILED, don't share this file: {len(moved)} number(s) changed, e.g. {moved[0]}")
    return ScrubResult(name, out, notes, ok, kept)


def _drop_app_props(xlsx: bytes) -> bytes:
    """openpyxl keeps docProps/app.xml as it is; it can carry the company name. Write a blank one."""
    import zipfile

    src = zipfile.ZipFile(io.BytesIO(xlsx))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            body = src.read(item.filename)
            if item.filename == "docProps/app.xml":
                body = re.sub(rb"<Company>.*?</Company>", b"<Company></Company>", body, flags=re.S)
                body = re.sub(rb"<Manager>.*?</Manager>", b"<Manager></Manager>", body, flags=re.S)
            dst.writestr(item, body)
    return buf.getvalue()


def scrubbed_name(name: str) -> str:
    p = Path(name)
    return f"{p.stem} (scrubbed){p.suffix}"


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="oyu-scrub", description="Remove names, contact details and the property name from a rent roll or T-12, numbers untouched, so it can be shared.")
    ap.add_argument("files", nargs="+", type=Path, help=".xlsx or .csv files")
    ap.add_argument("--property", action="append", default=[], metavar="TEXT", help="Text to replace with 'Sample Property' (property name, address, owner). Repeat for more.")
    ap.add_argument("--shape-only", action="store_true", help="Also multiply every dollar by one hidden random factor and replace unit numbers, keeping the layout. For sending a file outside your firm. Only send it if you're allowed to.")
    ap.add_argument("--out-dir", type=Path, default=None, help="Folder for the scrubbed copies (default: next to each file)")
    a = ap.parse_args(argv)
    if a.out_dir is not None:
        # "--out x.xlsx" reaches here as --out-dir (argparse accepts the short form): say so instead of a traceback.
        if a.out_dir.suffix.lower() in (".xlsx", ".xlsm", ".csv") or (a.out_dir.exists() and not a.out_dir.is_dir()):
            ap.error(f"--out-dir takes a folder, not a file name ({a.out_dir}). Each copy is named '<file> (scrubbed)'.")
        a.out_dir.mkdir(parents=True, exist_ok=True)
    stand = StandIns()
    failed = False
    for f in a.files:
        try:
            res = scrub_file(f.read_bytes(), f.name, a.property, stand, shape_only=a.shape_only)
        except (ValueError, OSError) as e:
            print(f"oyu-scrub: {e}", file=sys.stderr)
            failed = True
            continue
        out = (a.out_dir or f.parent) / scrubbed_name(f.name)
        out.write_bytes(res.data)
        print(f"Wrote {out}")
        for n in res.notes:
            print(f"  - {n}")
        if res.kept_text_columns:
            print(f"  - Left as they were (look before you share): {', '.join(res.kept_text_columns[:20])}")
        failed |= res.numbers_ok is False
    if a.shape_only:
        print("\nShape-only: dollars were scaled by a factor that isn't shown or saved anywhere. Totals still tie.")
    print("\nOpen each scrubbed file and look it over before you send it: no tool catches every name.")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
