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
_PAGE_RE = re.compile(r"\bpage\s+\d+(\s*(of|/)\s*\d+)?\b", re.I)


class PdfGrid(list):
    """A Grid (list of rows of Cells) plus notes on anything the PDF reader wasn't sure of."""

    from_pdf = True  # no merged cells: parsers shouldn't carry a header label across blank cells

    def __init__(self, rows=(), notes: list[tuple[str, str, str]] | None = None):
        super().__init__(rows)
        self.notes: list[tuple[str, str, str]] = notes or []  # (severity, message, ref)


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


@dataclass
class _Line:
    page: int
    number: int  # line number on its page, from 1
    top: float
    page_height: float
    segs: list[_Seg]
    overprinted: bool = False  # characters printed on top of each other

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


def _is_furniture(line: _Line, first_page_texts: set[str]) -> bool:
    """Page numbers, and titles / column headers that page 1 also prints, near the top or bottom of a later page.
    A line with a standalone number is a data row, never furniture: in a rent roll with one row per charge, "rubs 78.00"
    on page 2 reads exactly like a row on page 1 and must not be dropped."""
    if any(_PAGE_RE.search(s.text) for s in line.segs):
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
    table = [ln for ln in lines if len(ln.segs) >= 3]
    if not table:
        table = lines
    spans = [(s.x0, s.x1) for ln in table for s in ln.segs]
    if not spans:
        return []
    lo = int(min(a for a, _ in spans))
    hi = int(max(b for _, b in spans)) + 2
    cover = [0] * (hi - lo + 1)
    for a, b in spans:
        for x in range(int(a) - lo, int(b) - lo + 1):
            cover[x] += 1
    threshold = 1 if len(table) >= 20 else 0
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


def _two_numbers(text: str) -> bool:
    """'1,000.00 75.00': two numbers in one piece of text, so neither can be trusted."""
    tokens = text.split()
    return len(tokens) >= 2 and all(parse_number(t) is not None for t in tokens)


def read_pdf(data: bytes, filename: str) -> PdfGrid:
    """The whole PDF as one Grid: every page's lines in order, page furniture removed."""
    pages = _page_chars(data)
    if not pages:
        raise PdfError("This PDF has no pages.")
    notes: list[tuple[str, str, str]] = []
    all_lines: list[_Line] = []
    skipped_total = 0
    for p_idx, (height, chars, skipped) in enumerate(pages, start=1):
        skipped_total += skipped
        all_lines += _lines(p_idx, height, chars)
    if not all_lines:
        raise PdfError(
            "This PDF has no text in it. It looks like a scan or a picture of a report, which this tool doesn't read "
            "(it won't guess numbers from an image). Export the report from the property-management system as Excel, "
            "CSV or a regular PDF instead."
        )
    name = filename.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    empty_pages = [p for p, (_, chars, _) in enumerate(pages, start=1) if not chars]
    if empty_pages:
        notes.append(("warning", f"Page(s) {', '.join(map(str, empty_pages))} of the PDF have no readable text (a scanned page?) and were skipped. Check that nothing on them is missing.", f"{name} p{empty_pages[0]}"))
    if skipped_total:
        notes.append(("warning", f"{skipped_total} rotated or slanted character(s) in the PDF weren't read (often a watermark or a sideways label). Check that nothing is missing.", name))

    first_page_texts = {ln.text for ln in all_lines if ln.page == 1}
    kept = [ln for ln in all_lines if not _is_furniture(ln, first_page_texts)]
    cols = _columns(kept)
    grid = PdfGrid(notes=notes)
    merged_refs: list[str] = []
    run_together: list[str] = []
    run_together_text = ""
    for ln in kept:
        cells: list[list[str]] = [[] for _ in cols]
        for seg in ln.segs:
            cells[_column_of(seg, cols)].append(seg.text)
        row: list[Cell] = []
        for c_idx, parts in enumerate(cells, start=1):
            ref = f"{name} p{ln.page}!{get_column_letter(c_idx)}{ln.number}"
            if len(parts) > 1:
                merged_refs.append(ref)
            elif parts and _two_numbers(parts[0]):
                run_together.append(ref)
                run_together_text = parts[0]
            row.append(Cell(_normalize(" ".join(parts)) if parts else None, ref))
        grid.append(row)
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
    grid.notes.append(("info", f"Read from a PDF: {len(pages)} page(s), {len(kept)} line(s), {len(cols)} column(s) laid out from text positions. Where the file prints totals they're tied out; a misread column shows up there as a mismatch.", f"{name} p1"))
    return grid
