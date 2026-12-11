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

Then it re-reads the scrubbed file and checks every number the tool computes (units, rents, occupancy, NOI ...)
against the original. If anything moved, it says so: don't share that file. It can't know every way a file can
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


def _numbers(data: bytes, name: str) -> tuple[str, dict[str, float]] | None:
    """('rent roll' or 'T-12', metric name -> value) for a file, or None if it reads as neither."""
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
            return label, nums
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


def scrub_file(data: bytes, name: str, extra_names: list[str] | None = None, stand: StandIns | None = None) -> ScrubResult:
    stand = stand or StandIns()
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
        buf = io.StringIO()
        csv.writer(buf, lineterminator="\r\n").writerows(new)
        out = buf.getvalue().encode("utf-8-sig" if text.startswith("﻿") or data.startswith(b"\xef\xbb\xbf") else "utf-8")
    elif suffix in (".xlsx", ".xlsm"):
        wb = load_workbook(io.BytesIO(data), keep_vba=suffix == ".xlsm")
        for ws in wb.worksheets:
            cells = [list(r) for r in ws.iter_rows()]
            rows = [[c.value for c in r] for r in cells]
            new = _scrub_rows(rows, props, stand, f"{name} [{ws.title}]", notes, kept)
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
        label, b = before
        a = after[1] if after and after[0] == label else {}
        moved = [k for k in b if k not in a or abs(a[k] - b[k]) > 1e-6]
        ok = not moved
        if ok:
            notes.append(f"{name}: numbers check passed: all {len(b)} {label} numbers the tool computes are the same before and after")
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
    ap.add_argument("--out-dir", type=Path, default=None, help="Folder for the scrubbed copies (default: next to each file)")
    a = ap.parse_args(argv)
    stand = StandIns()
    failed = False
    for f in a.files:
        try:
            res = scrub_file(f.read_bytes(), f.name, a.property, stand)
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
    print("\nOpen each scrubbed file and look it over before you send it: no tool catches every name.")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
