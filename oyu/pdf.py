"""Read a text-based PDF report (a rent roll or T-12 printed from a property-management system) into a Grid.

No AI and no OCR. The PDF's own text is read with its position on the page, then:
  1. characters on the same baseline become a line;
  2. characters with a small gap between them become one piece of text (a "segment");
  3. columns are the x-ranges that the segments of table-like lines (3+ segments) cover, with the empty
     gutters between them as column breaks;
  4. each segment lands in the column it overlaps most.

Page furniture is dropped: "Page 2 of 3" lines, and lines in the top or bottom band of a later page that
repeat a line from page 1 word for word (the report title and the column header printed on every page).

Anything the reader isn't sure of goes in `PdfGrid.notes`, which the pipeline turns into flags:
two pieces of text that landed in the same cell, text it skipped, a page with no text.
A scanned PDF (an image with no text in it) is refused with a clear message rather than guessed at.

Cell refs look like "rent-roll.pdf p2!F14": page 2, line 14 on that page, column F as the reader laid it out.
Files are read from memory and never written to disk.
"""

from __future__ import annotations

import difflib
import io
import re
from dataclasses import dataclass

from openpyxl.utils import get_column_letter

from .readers import Cell, _normalize, parse_number

# A gap wider than this many font-sizes starts a new segment. A word space is about 0.25-0.3 of the font size;
# report columns are separated by several spaces.
SEGMENT_GAP = 0.8
# Characters whose baselines are within this many points sit on the same line.
LINE_TOLERANCE = 2.0
# Top and bottom bands of a page (share of page height) where repeated titles and headers are dropped.
BAND = 0.25
# On a scanned page, a gap wider than this many word-heights starts a new segment (a word space is about 0.3-0.4).
OCR_SEGMENT_GAP = 1.2
# An OCR word of one or two characters scored below this is "faint": it doesn't shape the columns, and it's
# dropped as a scanner speck if it lands between them.
OCR_FAINT = 60.0
_PAGE_RE = re.compile(r"\bpage\s+\d+(\s*(of|/)\s*\d+)?\b", re.I)
# The same footer as OCR reads it: "Page 1 of 3" comes back as "Page iol3" or "Page l of 3" (1 -> i/l/|, f -> l/1).
_OCR_PAGE_RE = re.compile(r"^\s*page\s*[\dil|!]{1,3}\s*[o0][fl1]?\s*[\dil|!]{1,3}\s*$", re.I)


class PdfGrid(list):
    """A Grid (list of rows of Cells) plus notes on anything the PDF reader wasn't sure of."""

    from_pdf = True  # no merged cells: parsers shouldn't carry a header label across blank cells
    tie_tolerance = 1.0  # how far a printed total may be from the sum of its parts; to the cent for a scan
    scanned = False  # some pages were read with OCR (oyu/ocr.py)

    def __init__(self, rows=(), notes: list[tuple[str, str, str]] | None = None):
        super().__init__(rows)
        self.notes: list[tuple[str, str, str]] = notes or []  # (severity, message, ref)
        # Scans: where each number-like OCR cell sits on its page, so scanfix can ask OCR to look again (read_again).
        self.ocr_boxes: dict[str, tuple[int, tuple[int, int, int, int]]] = {}  # cell ref -> (page index, pixel box)
        self._pdf: bytes | None = None  # the PDF itself, in memory only, for those second looks

    def read_again(self, refs: list[str]) -> dict[str, list[str]]:
        """Scans only: {cell ref: [text per look]} for the given cells, from OCR looking again at the same spot on
        the page (oyu/ocr.py read_again). Cells with no OCR box, or no OCR on this computer, are left out. Keyed by
        ref, so it still works on a copy of the grid with rows added or dropped."""
        if not self._pdf or not refs:
            return {}
        from . import ocr as _ocr

        wanted: dict[int, list[tuple[int, int, int, int]]] = {}
        order: dict[int, list[str]] = {}
        for rc in dict.fromkeys(refs):
            if rc in self.ocr_boxes:
                page, box = self.ocr_boxes[rc]
                wanted.setdefault(page, []).append(box)
                order.setdefault(page, []).append(rc)
        try:
            got = _ocr.read_again(self._pdf, wanted)
        except _ocr.OcrUnavailable:
            return {}
        return {rc: texts for page, rcs in order.items() for rc, texts in zip(rcs, got.get(page, []))}


@dataclass
class _Char:
    text: str
    x0: float
    x1: float
    top: float  # distance from the top of the page
    size: float


@dataclass
class _Seg:
    text: str
    x0: float
    x1: float
    conf: float = 100.0  # OCR confidence (0-100); text from the PDF's own text layer is 100
    malformed: bool = False  # OCR read something number-like that isn't shaped like a number
    ocr: bool = False
    faint: bool = False  # OCR: one or two characters read with low confidence; a speck if it sits between columns
    box: tuple[int, int, int, int] | None = None  # OCR: pixels on the page (ocr.Word.box)


@dataclass
class _Line:
    page: int
    number: int  # line number on its page, from 1
    top: float
    page_height: float
    segs: list[_Seg]
    overprinted: bool = False  # characters printed on top of each other
    ocr: bool = False  # read from a scanned page

    @property
    def text(self) -> str:
        return " ".join(s.text for s in self.segs)


class PdfError(ValueError):
    pass


def _page_chars(data: bytes) -> list[tuple[float, list[_Char], int]]:
    """(page height, characters, characters skipped) for each page."""
    from pdfminer.converter import PDFPageAggregator
    from pdfminer.layout import LTChar, LTContainer
    from pdfminer.pdfdocument import PDFEncryptionError, PDFPasswordIncorrect
    from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
    from pdfminer.pdfpage import PDFPage
    from pdfminer.pdfexceptions import PDFException
    from pdfminer.psexceptions import PSException

    rsrc = PDFResourceManager()
    device = PDFPageAggregator(rsrc, laparams=None)  # no layout guessing: raw characters with positions
    interp = PDFPageInterpreter(rsrc, device)
    pages: list[tuple[float, list[_Char], int]] = []

    def walk(obj, height: float, out: list[_Char], skipped: list[int]) -> None:
        for item in obj:
            if isinstance(item, LTChar):
                a, b, c, d, _, _ = item.matrix
                if abs(b) > 1e-6 or abs(c) > 1e-6:  # rotated or slanted text: don't guess its order
                    if item.get_text().strip():
                        skipped[0] += 1
                    continue
                t = item.get_text()
                if not t.strip():
                    continue  # spaces carry no value; gaps are measured from positions
                out.append(_Char(t, item.x0, item.x1, height - item.y1, item.size or (item.y1 - item.y0)))
            elif isinstance(item, LTContainer):
                walk(item, height, out, skipped)

    try:
        for page in PDFPage.get_pages(io.BytesIO(data)):
            interp.process_page(page)
            layout = device.get_result()
            chars: list[_Char] = []
            skipped = [0]
            walk(layout, layout.height, chars, skipped)
            pages.append((layout.height, chars, skipped[0]))
    except (PDFPasswordIncorrect, PDFEncryptionError) as e:
        raise PdfError("This PDF is password-protected. Remove the password (or export to Excel/CSV) and try again.") from e
    except (PDFException, PSException) as e:
        raise PdfError("This file couldn't be read as a PDF. Export the report to Excel or CSV, or re-save the PDF, and try again.") from e
    return pages


def _lines(page_no: int, height: float, chars: list[_Char]) -> list[_Line]:
    rows: list[list[_Char]] = []
    for ch in sorted(chars, key=lambda c: (c.top, c.x0)):
        if rows and abs(ch.top - rows[-1][0].top) <= LINE_TOLERANCE:
            rows[-1].append(ch)
        else:
            rows.append([ch])
    lines: list[_Line] = []
    for row in rows:
        row.sort(key=lambda c: c.x0)
        segs: list[_Seg] = []
        prev: _Char | None = None
        overprinted = False
        for ch in row:
            if prev is not None and ch.x0 < prev.x1 - 0.3 * max(ch.size, 1.0):
                overprinted = True
            gap_limit = SEGMENT_GAP * max(ch.size, prev.size if prev else 0, 1.0)
            if prev is None or ch.x0 - prev.x1 > gap_limit:
                segs.append(_Seg(ch.text, ch.x0, ch.x1))
            else:
                # A word space is narrower than a segment gap; put one back if the gap looks like a space.
                space = " " if ch.x0 - prev.x1 > 0.15 * max(ch.size, 1.0) else ""
                segs[-1] = _Seg(segs[-1].text + space + ch.text, segs[-1].x0, ch.x1)
            prev = ch
        lines.append(_Line(page_no, len(lines) + 1, row[0].top, height, segs, overprinted))
    return lines


def _ocr_lines(page_no: int, height: float, words: list) -> list[_Line]:
    """Lines from OCR words (oyu/ocr.py): words whose middles sit at the same height form a line; words closer
    than about a character apart form one segment, like characters do on a text page."""
    if not words:
        return []
    heights = sorted(w.bottom - w.top for w in words)
    h_med = heights[len(heights) // 2] or 1.0
    rows: list[list] = []
    centers: list[float] = []
    for w in sorted(words, key=lambda w: ((w.top + w.bottom) / 2, w.x0)):
        mid = (w.top + w.bottom) / 2
        if rows and abs(mid - centers[-1]) <= 0.45 * h_med:
            rows[-1].append(w)
            centers[-1] = sum((x.top + x.bottom) / 2 for x in rows[-1]) / len(rows[-1])
        else:
            rows.append([w])
            centers.append(mid)
    lines: list[_Line] = []
    for row in rows:
        row.sort(key=lambda w: w.x0)
        segs: list[_Seg] = []
        prev = None
        for w in row:
            faint = len(w.text) <= 2 and w.conf < OCR_FAINT
            if prev is None or w.x0 - prev.x1 > OCR_SEGMENT_GAP * h_med or faint or segs[-1].faint:
                segs.append(_Seg(w.text, w.x0, w.x1, w.conf, w.malformed, True, faint, w.box))
            else:
                s = segs[-1]
                # One number OCR split in two at a faint comma ('(6 446.40)'): join it back, but mark it so it's checked.
                split_number = w.x0 - prev.x1 < 0.6 * h_med and _NUMBER_PIECE.match(s.text) and _NUMBER_PIECE.match(w.text) and not s.text.endswith(")")
                sep = "" if split_number else " "
                box = (min(s.box[0], w.box[0]), min(s.box[1], w.box[1]), max(s.box[2], w.box[2]), max(s.box[3], w.box[3])) if s.box and w.box else None
                segs[-1] = _Seg(s.text + sep + w.text, s.x0, w.x1, min(s.conf, w.conf) if not split_number else 0.0,
                                s.malformed or w.malformed or bool(split_number), True, box=box)
            prev = w
        lines.append(_Line(page_no, len(lines) + 1, min(w.top for w in row), height, segs, ocr=True))
    return lines


def _is_furniture(line: _Line, first_page_texts: set[str]) -> bool:
    """Page numbers, and titles / column headers that page 1 also prints, near the top or bottom of a later page.
    A line with a standalone number is a data row, never furniture: in a rent roll with one row per charge, "rubs 78.00"
    on page 2 reads exactly like a row on page 1 and must not be dropped."""
    if any(_PAGE_RE.search(s.text) for s in line.segs):
        return True
    if line.ocr and (line.top < BAND * line.page_height or line.top > (1 - BAND) * line.page_height) and any(
            _OCR_PAGE_RE.match(s.text) for s in line.segs):
        return True  # a misread page number at the top or bottom of a scanned page
    if line.page > 1 and line.ocr and (line.top < BAND * line.page_height or line.top > (1 - BAND) * line.page_height):
        # A scan reads the same title slightly differently on each page: close enough to a page-1 line is a match.
        # Only lines without a standalone amount, so a data row is never dropped.
        if not any(parse_number(s.text.strip()) is not None for s in line.segs if "/" not in s.text) and any(
            difflib.SequenceMatcher(None, line.text, t).ratio() >= (0.7 if len(line.text) >= 20 else 0.8) for t in first_page_texts
        ):
            return True
    if line.page > 1 and line.text in first_page_texts:
        if any(parse_number(s.text.strip()) is not None for s in line.segs):
            return False
        in_band = line.top < BAND * line.page_height or line.top > (1 - BAND) * line.page_height
        return in_band
    return False


def _columns(lines: list[_Line]) -> list[tuple[float, float]]:
    """Column x-ranges: where segments of table-like lines sit, split at empty gutters.

    With 20+ table lines a gutter may be crossed by one stray segment (a long name) and still count as a
    gutter, so one overlong cell can't merge two columns. Every real column has at least its header plus a value."""
    table = [ln for ln in lines if len([s for s in ln.segs if not s.faint]) >= 3]
    if not table:
        table = lines
    spans = [(s.x0, s.x1) for ln in table for s in ln.segs if not s.faint]
    if not spans:
        return []
    lo = int(min(a for a, _ in spans))
    hi = int(max(b for _, b in spans)) + 2
    cover = [0] * (hi - lo + 1)
    for a, b in spans:
        for x in range(int(a) - lo, int(b) - lo + 1):
            cover[x] += 1
    threshold = 1 if len(table) >= 20 else 0
    if any(ln.ocr for ln in table):
        # OCR boxes wobble, a scanned title or footer reads a little differently on every page (so it isn't always
        # dropped as furniture), and a long scan has hundreds of rows: let up to 3 rows, or 1 in 50, cross a gutter.
        threshold = max(threshold, 3, len(table) // 50)
    cols: list[tuple[float, float]] = []
    start = None
    for i, c in enumerate(cover):
        if c > threshold and start is None:
            start = i
        elif c <= threshold and start is not None:
            cols.append((start + lo, i - 1 + lo))
            start = None
    if start is not None:
        cols.append((start + lo, hi))
    return cols


def _column_of(seg: _Seg, cols: list[tuple[float, float]]) -> int:
    """The column a segment overlaps. A title that runs across several columns goes in the first one."""
    touching = [i for i, (a, b) in enumerate(cols) if min(seg.x1, b) - max(seg.x0, a) > 0]
    if touching:
        return touching[0]
    mid = (seg.x0 + seg.x1) / 2  # sits in a gutter: nearest column
    return min(range(len(cols)), key=lambda i: min(abs(mid - cols[i][0]), abs(mid - cols[i][1])))


# A piece of a number: '(6', '446.40)', '1', '234.56'.
_NUMBER_PIECE = re.compile(r"^\(?-?\$?[\d,.]+\)?-?$")
# A cell OCR read as one amount, count or date (after oyu/ocr.py's shape check).
_OCR_NUMBER = re.compile(r"^\(?-?\$?[\d,]+(\.\d+)?\)?-?%?$|^\d{1,2}/\d{1,2}/\d{2,4}$")
OCR_LOW_CONFIDENCE = 80.0
# An OCR amount: optional sign, digits with separators, optional sign. Groups: sign, body, sign.
_AMOUNT = re.compile(r"^(\(|-)?(\d[\d.,]*)(\)|-)?$")  # same as oyu/ocr.LOW_CONFIDENCE; kept here so this module loads without the OCR add-on


def _shape(text: str) -> tuple[bool, int] | None:
    """(has thousands commas or is under 1,000, digits after the decimal point) for an amount; None for dates, percents
    and codes like '4000-0000'."""
    if "/" in text or text.endswith("%") or re.search(r"\d-\d", text):
        return None
    digits = re.sub(r"[^\d.,]", "", text)
    whole, _, frac = digits.partition(".")
    commas_ok = len(whole.replace(",", "")) < 4 or "," in whole
    return commas_ok, len(frac)


def _ocr_formats(grid: PdfGrid, ocr_cells: list[tuple[int, int, str, bool]]) -> tuple[list[str], list[tuple[str, str]]]:
    """Check each OCR amount against how the rest of its column is printed. Returns (refs re-punctuated, unreadable).

    On a blurry scan a comma and a period look alike, so '22.100.00', '1876.87' or '1.260' turn up in a column where
    9 in 10 values are printed '1,234.56' (or '1,260'). The column's own format then says what the punctuation must be:
    with two decimals, the last two digits are cents; with none, every separator is a thousands comma. The digits are
    kept exactly as read, only the punctuation is redone, and the cell is listed as low confidence. A value whose digits
    don't fit its column (three decimals where it has two, a stray mark) is left as text, so the parsers flag it as
    unreadable instead of using a wrong number."""
    by_col: dict[int, list[tuple[int, str, bool]]] = {}
    for r, c, text, malformed in ocr_cells:
        by_col.setdefault(c, []).append((r, text, malformed))
    fixed: list[str] = []
    bad: list[tuple[str, str]] = []
    for c, items in by_col.items():
        shapes = [s for s in (_shape(t) for _, t, m in items if not m) if s is not None]
        decimals = None  # the column's number of decimals, when 9 in 10 values agree
        commas = False
        if len(shapes) >= 10:
            for n in (0, 2):
                if sum(1 for s in shapes if s[1] == n) / len(shapes) >= 0.9:
                    decimals = n
            commas = sum(1 for s in shapes if s[0]) / len(shapes) >= 0.9
        for r, text, malformed in items:
            shape = None if malformed else _shape(text)
            if not malformed and (shape is None or ((decimals is None or shape[1] == decimals) and (not commas or shape[0]))):
                continue
            ref = grid[r][c].ref
            m = _AMOUNT.match(text)
            value = None
            if m and decimals is not None:
                body = m.group(2)
                tail = re.split(r"[.,]", body)[-1] if re.search(r"[.,]", body) else ""
                digits = re.sub(r"\D", "", body)
                if decimals == 2 and len(tail) == 2:
                    value = float(f"{int(digits[:-2] or '0')}.{digits[-2:]}")
                elif decimals == 0 and (tail == "" or len(tail) == 3):
                    value = float(int(digits))
            if value is not None:
                grid[r][c] = Cell(-value if m.group(1) or m.group(3) else value, ref)
                fixed.append(ref)
            else:
                grid[r][c] = Cell(text, ref)
                bad.append((ref, text))
    return fixed, bad


def _ocr_note(name: str, pages: list[int], low_conf: list[str], unreadable: list[tuple[str, str]], angles: list[float], specks: int = 0) -> tuple[str, str, str]:
    where = f"Page{'s' if len(pages) > 1 else ''} {_ranges(pages)}"
    msg = (f"{where} of {name} {'are' if len(pages) > 1 else 'is a'} scanned picture{'s' if len(pages) > 1 else ''}, read with OCR on this computer "
           "(nothing was sent anywhere). Every value from a scan is a machine reading of an image, so check the key figures against it.")
    if low_conf:
        msg += f" {len(low_conf)} value(s) were read with low confidence (first at {low_conf[0]})."
    if unreadable:
        msg += (f" {len(unreadable)} value(s) couldn't be read cleanly (first at {unreadable[0][0]}: '{unreadable[0][1]}') and are left "
                "as text, so they're flagged wherever they're used.")
    if any(abs(a) >= 0.05 for a in angles):
        msg += f" The page{'s were' if len(pages) > 1 else ' was'} straightened by up to {max(abs(a) for a in angles):.1f} degrees first."
    if specks:
        msg += f" {specks} faint mark(s) between columns were taken for scanner specks and left out."
    msg += (" The file's own totals are tied out to the cent, so a misread amount they cover shows up as a mismatch. Values no "
            "printed total covers (dates, unit numbers, square feet, deposits) can't be checked that way: compare them with the scan.")
    first = low_conf[0] if low_conf else unreadable[0][0] if unreadable else f"{name} p{pages[0]}"
    return ("warning", msg, first)


def _ranges(nums: list[int]) -> str:
    out, start = [], None
    for i, n in enumerate(nums):
        if start is None:
            start = n
        if i + 1 == len(nums) or nums[i + 1] != n + 1:
            out.append(f"{start}" if start == n else f"{start}-{n}")
            start = None
    return ", ".join(out)


def _two_numbers(text: str) -> bool:
    """'1,000.00 75.00': two numbers in one piece of text, so neither can be trusted."""
    tokens = text.split()
    return len(tokens) >= 2 and all(parse_number(t) is not None for t in tokens)


def read_pdf(data: bytes, filename: str, ocr: bool = True) -> PdfGrid:
    """The whole PDF as one Grid: every page's lines in order, page furniture removed.
    Pages with no text (scans) are read with OCR on this computer when it's installed (oyu/ocr.py); ocr=False skips them."""
    pages = _page_chars(data)
    if not pages:
        raise PdfError("This PDF has no pages.")
    name = filename.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    notes: list[tuple[str, str, str]] = []
    blank = [i for i, (_, chars, _) in enumerate(pages) if not chars]  # 0-based
    scanned: dict[int, tuple[float, list, float]] = {}
    ocr_reason = None
    if blank and ocr:
        from . import ocr as _ocr

        ocr_reason = _ocr.missing()
        if not ocr_reason:
            try:
                scanned = _ocr.read_pages(data, blank)
            except _ocr.OcrUnavailable as e:
                ocr_reason = str(e)
    all_lines: list[_Line] = []
    skipped_total = 0
    for p_idx, (height, chars, skipped) in enumerate(pages, start=1):
        skipped_total += skipped
        if p_idx - 1 in scanned:
            all_lines += _ocr_lines(p_idx, *scanned[p_idx - 1][:2])
        else:
            all_lines += _lines(p_idx, height, chars)
    if not all_lines:
        if scanned:
            raise PdfError("This PDF has no text in it: it looks like a scan, and OCR found no words on it either. The picture may be too faint or blurry to read. "
                           "Export the report from the property-management system as Excel, CSV or a regular PDF instead.")
        how = f" Reading scans needs OCR on this computer, and {ocr_reason}." if ocr_reason else ""
        raise PdfError(
            "This PDF has no text in it. It looks like a scan or a picture of a report." + how + " Export the report from the "
            "property-management system as Excel, CSV or a regular PDF instead."
        )
    empty_pages = [i + 1 for i in blank if i not in scanned]
    if empty_pages:
        why = f" OCR isn't available: {ocr_reason}." if ocr_reason else ""
        notes.append(("warning", f"Page(s) {', '.join(map(str, empty_pages))} of the PDF have no readable text (a scanned page?) and were skipped.{why} Check that nothing on them is missing.", f"{name} p{empty_pages[0]}"))
    if skipped_total:
        notes.append(("warning", f"{skipped_total} rotated or slanted character(s) in the PDF weren't read (often a watermark or a sideways label). Check that nothing is missing.", name))

    first_page_texts = {ln.text for ln in all_lines if ln.page == 1}
    kept = [ln for ln in all_lines if not _is_furniture(ln, first_page_texts)]
    cols = _columns(kept)
    grid = PdfGrid(notes=notes)
    merged_refs: list[str] = []
    run_together: list[str] = []
    run_together_text = ""
    specks = 0
    low_conf: list[str] = []  # OCR cells read with low confidence (kept)
    unreadable: list[tuple[str, str]] = []  # OCR cells that look like numbers but aren't shaped like one (kept as text)
    ocr_cells: list[tuple[int, int, str, bool]] = []  # (grid row, column, OCR text, malformed) of number-like OCR cells
    for ln in kept:
        cells: list[list[_Seg]] = [[] for _ in cols]
        for seg in ln.segs:
            if seg.faint and not any(min(seg.x1, b) - max(seg.x0, a) > 0 for a, b in cols):
                specks += 1  # a faint mark between columns
                continue
            cells[_column_of(seg, cols)].append(seg)
        row: list[Cell] = []
        for c_idx, segs in enumerate(cells, start=1):
            parts = [s.text for s in segs]
            ref = f"{name} p{ln.page}!{get_column_letter(c_idx)}{ln.number}"
            if len(parts) > 1:
                merged_refs.append(ref)
            elif parts and _two_numbers(parts[0]):
                run_together.append(ref)
                run_together_text = parts[0]
            text = " ".join(parts)
            if segs and segs[0].ocr and len(segs) == 1 and (segs[0].malformed or _OCR_NUMBER.match(text)):
                ocr_cells.append((len(grid), c_idx - 1, text, segs[0].malformed))
                if segs[0].box:
                    grid.ocr_boxes[ref] = (ln.page - 1, segs[0].box)
                if segs[0].conf < OCR_LOW_CONFIDENCE and not segs[0].malformed:
                    low_conf.append(ref)
            if any(s.malformed for s in segs):
                row.append(Cell(text, ref))  # left as text for now: never read as a number unless _ocr_formats fixes it
                continue
            row.append(Cell(_normalize(text) if parts else None, ref))
        grid.append(row)
    fixed, bad = _ocr_formats(grid, ocr_cells)
    low_conf += fixed
    unreadable += bad
    over = [f"{name} p{ln.page} line {ln.number}" for ln in kept if ln.overprinted]
    if over:
        grid.notes.append((
            "warning",
            f"On {len(over)} line(s) of the PDF, text is printed on top of other text (first at {over[0]}), so those "
            "cells may be garbled or a value may be missing from its column. Check them against the PDF.",
            over[0],
        ))
    if run_together:
        grid.notes.append((
            "warning",
            f"In {len(run_together)} PDF cell(s) two numbers are printed so close together they read as one piece of text "
            f"(first at {run_together[0]}: '{run_together_text}'). They aren't read as a number, so check those cells.",
            run_together[0],
        ))
    for c_idx in range(len(cols)):
        filled = [row[c_idx] for row in grid if not row[c_idx].is_empty]
        if len(filled) == 1 and len(kept) >= 5:
            grid.notes.append((
                "warning",
                f"'{filled[0].text}' at {filled[0].ref} lines up with nothing else in the PDF (no header or other values above or below it), "
                "so it may not be read as part of any column. Check it.",
                filled[0].ref,
            ))
    if merged_refs:
        grid.notes.append((
            "warning",
            f"In {len(merged_refs)} PDF cell(s) two pieces of text landed in the same column and were joined "
            f"(first at {merged_refs[0]}). A joined number can't be read, so it's flagged where it's used; check those cells.",
            merged_refs[0],
        ))
    if scanned:
        grid.tie_tolerance = 0.005
        grid.scanned = True
        grid._pdf = data
        grid.notes.append(_ocr_note(name, sorted(i + 1 for i in scanned), low_conf, unreadable, [a for _, _, a in scanned.values()], specks))
    grid.notes.append(("info", f"Read from a PDF: {len(pages)} page(s), {len(kept)} line(s), {len(cols)} column(s) laid out from text positions. Where the file prints totals they're tied out; a misread column shows up there as a mismatch.", f"{name} p1"))
    return grid
