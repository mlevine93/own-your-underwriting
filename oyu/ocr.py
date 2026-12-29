"""Read a scanned (image-only) PDF page with OCR, on this computer.

The page picture is turned into words with their positions by Tesseract (an open-source OCR program, Apache-2.0),
run as a separate program on this machine. Nothing is sent anywhere, and nothing is written to disk: the page
image goes to Tesseract through a pipe and the words come back the same way.

What this module does, in order:
  1. render each page at 300 dpi (pypdfium2), gray;
  2. clean it up: remove scanner speckle (median filter) and straighten a slightly rotated page (deskew);
  3. ask Tesseract for every word with its box and how sure it is (0-100);
  4. re-read any number Tesseract wasn't sure of, or that isn't shaped like a printed number
     ("1,234.56", "(820.00)"), with Tesseract told to expect only digits and number marks.

A number is never repaired by guessing. A value that still isn't well-formed after the digits-only re-read is
kept as text, so the parsers count it as unreadable and raise an error on it. A value that reads cleanly but with
low confidence is kept and listed in a warning. The parsers' tie-outs (each T-12 line's months against its total,
section and grand totals, the rent roll's total row) then catch a misread digit as a mismatch.

The words come back in PDF points (1/72 inch), the same units as a text PDF, so oyu/pdf.py lays out OCR pages
and text pages the same way.
"""

from __future__ import annotations

import csv
import io
import os
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass

DPI = 300
# A word Tesseract scores below this (0-100) is low confidence: its value is kept but listed in a warning.
LOW_CONFIDENCE = 80.0
# How far to look for the page's tilt, in degrees, and in what steps.
DESKEW_RANGE = 2.0
DESKEW_STEP = 0.1
# A dark run longer than this share of the page width, in one pixel row, is a ruled line (see _erase_rules).
RULE_SHARE = 0.12
# Values re-read in one Tesseract run (stacked in one strip of image, which must stay under 32,767 pixels tall).
REREAD_BATCH = 200
# Characters allowed on the digits-only re-read.
NUMBER_CHARS = "0123456789,.()-/%"
# Tesseract's local (Sauvola) thresholding copes with gray, uneven scans much better than one global cut-off.
SAUVOLA = ["-c", "thresholding_method=2"]
# A '$' or '§' where a digit belongs ('$,597.93', '1,$00.00'): on a blurry scan that's almost always a 5 misread.
_SIGN_IN_DIGITS = re.compile(r"§|[$S](?=[,.])|(?<=[\d,.])[$S]|S(?=\d)")
# A printed amount, count or date: 1,234.56  (1,234.56)  -45.00  $820  1234  12.5%  11/30/2026
_WELL_FORMED = re.compile(
    r"^(\(?-?\$?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\)?-?%?|\d{1,2}/\d{1,2}/\d{2,4}|\d+(-\d+)+)$"
)


# Marks kept on their own because they join words in labels: 'A1 - 1x1', 'Repairs / Maintenance', 'Month Year = 11/2026'.
JOINERS = {"-", "–", "/", "&", "=", "#"}
# A rule or smudge read as dashes with a letter stuck on: '—s', '__—s'.
_SPECK = re.compile(r"^[—–_\-~=]+\w?$|^\w?[—–_~=]+$")


class OcrUnavailable(RuntimeError):
    pass


@dataclass
class Word:
    text: str
    x0: float  # points from the left
    x1: float
    top: float  # points from the top of the page
    bottom: float
    conf: float  # 0-100, Tesseract's own score (after a re-read, the re-read's score)
    reread: bool = False  # re-read digits-only because the first read was unsure or malformed
    malformed: bool = False  # looks like a number but isn't shaped like one even after the re-read: kept as text
    box: tuple[int, int, int, int] | None = None  # pixels on the cleaned page, for a second look (see read_again)


def bundled_dir() -> str | None:
    """The copy of Tesseract the Windows app ships with (packaging/windows/build.py puts it in a 'tesseract' folder
    next to the app), or None when not running as that app or the folder isn't there."""
    if not getattr(sys, "frozen", False):
        return None
    d = os.path.join(os.path.dirname(sys.executable), "tesseract")
    return d if os.path.exists(os.path.join(d, "tesseract.exe")) else None


def tesseract_path() -> str | None:
    """The Tesseract program: OYU_TESSERACT if set, else the copy bundled with the Windows app, else on PATH,
    else the usual Windows install folder."""
    env = os.environ.get("OYU_TESSERACT")
    if env:
        return env if os.path.exists(env) else None
    bundled = bundled_dir()
    if bundled:
        return os.path.join(bundled, "tesseract.exe")
    found = shutil.which("tesseract")
    if found:
        return found
    for base in (os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("LOCALAPPDATA", "")):
        cand = os.path.join(base, "Tesseract-OCR", "tesseract.exe") if base else ""
        if cand and os.path.exists(cand):
            return cand
    return None


def missing() -> str | None:
    """Why scanned pages can't be read on this computer, or None if they can."""
    if sys.platform == "emscripten":
        return "the in-browser version can't run OCR (the installed app can: see docs/SCANNED.md)"
    try:
        import pypdfium2  # noqa: F401
        from PIL import Image  # noqa: F401
    except ImportError:
        return "the PDF page renderer isn't installed (pip install pypdfium2)"
    if not tesseract_path():
        return "Tesseract (the free OCR program) isn't installed on this computer (see docs/SCANNED.md)"
    return None


def _render(data: bytes, pages: list[int]):
    """{page index: gray PIL image at DPI} for the given 0-based pages."""
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(data)
    try:
        out = {}
        for i in pages:
            page = doc[i]
            out[i] = page.render(scale=DPI / 72, grayscale=True).to_pil().convert("L")
            page.close()
        return out
    finally:
        doc.close()


def _tilt(img) -> float:
    """The angle (degrees) that makes the text rows straightest: the one whose row profile is most uneven."""
    from PIL import Image, ImageOps

    small = img.copy()
    small.thumbnail((1400, 1400))
    ink = ImageOps.invert(small).point(lambda v: 255 if v > 90 else 0)
    best, best_score = 0.0, -1.0
    steps = int(round(DESKEW_RANGE / DESKEW_STEP))
    for k in range(-steps, steps + 1):
        a = k * DESKEW_STEP
        r = ink.rotate(a, resample=Image.NEAREST, fillcolor=0) if k else ink
        rows = _row_sums(r)
        mean = sum(rows) / len(rows)
        score = sum((v - mean) ** 2 for v in rows)
        if score > best_score:
            best, best_score = a, score
    return best


def _row_sums(img) -> list[int]:
    w, h = img.size
    data = img.tobytes()
    return [sum(data[y * w : (y + 1) * w]) for y in range(h)]


def _clean(img):
    """Speckle out, page straightened, gray kept (Tesseract binarizes it itself)."""
    from PIL import Image, ImageFilter

    img = img.filter(ImageFilter.MedianFilter(3))
    angle = _tilt(img)
    if angle:
        img = img.rotate(angle, resample=Image.BICUBIC, fillcolor=255)
    return _erase_rules(img), angle


def _erase_rules(img):
    """Paint out ruled lines (a header underline, a line above a total). Tesseract reads a line touching the text under
    it as part of that text, which garbles the first row of a table. A pixel row is a rule if it has one dark run
    longer than RULE_SHARE of the page width; letters never do."""
    w, h = img.size
    ink = img.point(lambda v: 0 if v < 140 else 255).tobytes()
    long_run = re.compile(b"\x00{%d,}" % int(w * RULE_SHARE))
    rules = [y for y in range(h) if ink.count(0, y * w, (y + 1) * w) >= w * RULE_SHARE and long_run.search(ink, y * w, (y + 1) * w)]
    if not rules:
        return img
    from PIL import ImageDraw

    img = img.copy()
    draw = ImageDraw.Draw(img)
    for y in rules:
        m = long_run.search(ink, y * w, (y + 1) * w)
        while m:
            # The rule's blurred gray edges too: two pixel rows either side.
            draw.rectangle((m.start() - y * w, y - 2, m.end() - y * w, y + 2), fill=255)
            m = long_run.search(ink, m.end(), (y + 1) * w)
    return img


def _run(img, args: list[str]) -> str:
    exe = tesseract_path()
    if not exe:
        raise OcrUnavailable(missing() or "Tesseract isn't installed")
    buf = io.BytesIO()
    img.save(buf, "PNG")
    env = dict(os.environ, OMP_THREAD_LIMIT="1")
    bundled = bundled_dir()
    if bundled and exe.startswith(bundled):
        env["TESSDATA_PREFIX"] = os.path.join(bundled, "tessdata")  # its language data, not some other install's
    proc = subprocess.run([exe, "stdin", "stdout", *args], input=buf.getvalue(), capture_output=True, env=env, timeout=300)
    if proc.returncode != 0:
        raise OcrUnavailable("Tesseract couldn't read the page: " + proc.stderr.decode("utf-8", "replace").strip()[:200])
    return proc.stdout.decode("utf-8", "replace")


def _tsv_words(tsv: str) -> list[tuple[str, int, int, int, int, float]]:
    """(text, left, top, width, height, conf) for each word in Tesseract's TSV output."""
    out = []
    for row in csv.DictReader(io.StringIO(tsv), delimiter="\t", quoting=csv.QUOTE_NONE):
        text = (row.get("text") or "").strip()
        if row.get("level") != "5" or not text:
            continue
        out.append((text, int(row["left"]), int(row["top"]), int(row["width"]), int(row["height"]), float(row["conf"])))
    return out


def _numberish(text: str) -> bool:
    """Mostly digits: a value, not a label. '(8,451.12)', '§,597.93' and 'S,597.93' are; 'Unit 104', 'A1' and '1x1' aren't.
    The only letters allowed are ones OCR mistakes for digits (S, O, l, I, B, Z)."""
    t = text.strip(" .,:;'\"|_-—=*")
    if not t or any(ch.isalpha() and ch not in "SOlIBZ" for ch in t):
        return False
    digits = sum(ch.isdigit() for ch in t)
    return digits >= 2 and digits >= 0.5 * len(t)


def _digits(text: str) -> str:
    return re.sub(r"\D", "", text)


def well_formed(text: str) -> bool:
    return bool(_WELL_FORMED.match(text))


def _strip_edges(text: str) -> str:
    """Scanner dirt read as marks next to a number: '‘2,249.72', '3,975.00"', '1,000.00-' after a dash-like speck stays."""
    return text.strip(" .,:;'\"|_—=*`‘’“”•»«")


def _reread_many(img, boxes: list[tuple[int, int, int, int]], look=None, digits_only: bool = True) -> list[tuple[str, float]]:
    """Read values again, digits and number marks only: every box cut out and stacked one under the other on a
    blank strip with room between them, so one Tesseract run re-reads a whole page's worth. Returns (text, confidence)
    per box, in order; ("", 0) where nothing was read. `look` changes each cut-out first (see LOOKS); digits_only=False
    lets Tesseract print any character, so a '5' it takes for '§' or '$' comes back as that mark instead of vanishing."""
    from PIL import Image

    if not boxes:
        return []
    batch = REREAD_BATCH // 2 if look else REREAD_BATCH  # a cut-out drawn twice as big takes twice the height
    if len(boxes) > batch:  # Tesseract refuses images over 32,767 pixels tall
        return _reread_many(img, boxes[:batch], look, digits_only) + _reread_many(img, boxes[batch:], look, digits_only)
    pad, gap = 10, 24
    crops = [img.crop((max(0, x0 - pad), max(0, y0 - pad), x1 + pad, y1 + pad)) for x0, y0, x1, y1 in boxes]
    if look:
        crops = [look(c) for c in crops]
    width = max(c.width for c in crops) + 2 * pad
    height = sum(c.height + gap for c in crops) + gap
    strip = Image.new("L", (width, height), 255)
    spans = []
    y = gap
    for c in crops:
        strip.paste(c, (pad, y))
        spans.append((y, y + c.height))
        y += c.height + gap
    only = ["-c", f"tessedit_char_whitelist={NUMBER_CHARS}"] if digits_only else []
    words = _tsv_words(_run(strip, ["--psm", "6", *SAUVOLA, *only, "tsv"]))
    found: list[list[tuple[int, str, float]]] = [[] for _ in boxes]
    for text, left, top, w, h, conf in words:
        mid = top + h / 2
        for i, (a, b) in enumerate(spans):
            if a <= mid <= b:
                found[i].append((left, text, conf))
                break
    out = []
    for parts in found:
        parts.sort()
        out.append(("".join(t for _, t, _ in parts), min(c for _, _, c in parts)) if parts else ("", 0.0))
    return out


def _bigger(img):
    from PIL import Image

    return img.resize((img.width * 2, img.height * 2), Image.LANCZOS)


def _softer(img):
    from PIL import ImageFilter

    return img.filter(ImageFilter.GaussianBlur(1))


def _bolder(img):
    from PIL import ImageFilter

    return img.filter(ImageFilter.MinFilter(3))  # dark strokes one pixel thicker: a broken '5' closes up


def _thinner(img):
    from PIL import ImageFilter

    return img.filter(ImageFilter.MaxFilter(3))  # dark strokes one pixel thinner: a smudged '9' opens up


# Other ways to look at the same printed number: (change to the cut-out, digits and number marks only?). As is,
# drawn twice as big, softened, with bolder strokes, with thinner ones, and as is with any character allowed (a
# rough '5' often reads as '§' or '$', which the digits-only reads drop: '$50.00' for 550.00). A rough scan reads
# differently each way, and on the rough Wrenfield T-12 one of them often finds the printed digits where the first
# read didn't. They are only ever candidates: oyu/scanfix.py uses one only where the report's own totals then tie,
# and a misread that every look agrees on stays a misread.
LOOKS = ((None, True), (_bigger, True), (_softer, True), (_bolder, True), (_thinner, True), (None, False))


def read_again(data: bytes, wanted: dict[int, list[tuple[int, int, int, int]]]) -> dict[int, list[list[str]]]:
    """Second looks at some numbers on scanned pages: {page index: [box, ...]} (boxes as Word.box) ->
    {page index: [[text per look in LOOKS], ...]}, digits and number marks only. The page is drawn and cleaned
    exactly as on the first read, in memory, so the boxes land on the same pixels."""
    out: dict[int, list[list[str]]] = {}
    if not wanted or missing():
        return out
    from concurrent.futures import ThreadPoolExecutor

    pages = {i: _clean(raw)[0] for i, raw in _render(data, sorted(wanted)).items()}
    jobs = [(i, n) for i in pages for n in range(len(LOOKS))]
    # Each look on each page is its own Tesseract process, so they run side by side (as read_pages does).
    with ThreadPoolExecutor(max_workers=max(1, min(len(jobs), os.cpu_count() or 2, 8))) as pool:
        reads = dict(zip(jobs, pool.map(lambda job: _reread_many(pages[job[0]], wanted[job[0]], *LOOKS[job[1]]), jobs)))
    for i in pages:
        out[i] = [[_strip_edges(reads[(i, n)][k][0]) for n in range(len(LOOKS))] for k in range(len(wanted[i]))]
    return out


def read_pages(data: bytes, pages: list[int]) -> dict[int, tuple[float, list[Word], float]]:
    """{page index: (page height in points, words, tilt corrected in degrees)} for each scanned page."""
    reason = missing()
    if reason:
        raise OcrUnavailable(reason)
    images = _render(data, pages)
    # Each page is its own Tesseract process (OMP_THREAD_LIMIT=1), so pages run side by side: a 21-page scanned rent
    # roll took ~80 s one page at a time. Results don't depend on the order, so the output is the same.
    workers = max(1, min(len(images), os.cpu_count() or 2, 8))
    if workers == 1:
        return {i: _read_page(raw) for i, raw in images.items()}
    from concurrent.futures import ThreadPoolExecutor

    with ThreadPoolExecutor(max_workers=workers) as pool:
        done = dict(zip(images, pool.map(_read_page, images.values())))
    return {i: done[i] for i in images}


def _read_page(raw) -> tuple[float, list[Word], float]:
    """One rendered page: (page height in points, words, tilt corrected in degrees)."""
    scale = 72 / DPI
    img, angle = _clean(raw)
    words: list[Word] = []
    again: list[tuple[Word, tuple[int, int, int, int]]] = []  # number-like words to re-read digits-only
    for text, left, top, width, height, conf in _tsv_words(_run(img, ["--psm", "6", *SAUVOLA, "tsv"])):
        if text not in JOINERS and (not any(ch.isalnum() for ch in text) or _SPECK.match(text)):
            continue  # scanner specks and rules read as '.', ':', '—', '__—s': no value in them
        w = Word(text, left * scale, (left + width) * scale, top * scale, (top + height) * scale, conf,
                 box=(left, top, left + width, top + height))
        if _numberish(text):
            w.text = _strip_edges(text)
            if not well_formed(w.text) or conf < LOW_CONFIDENCE or _SIGN_IN_DIGITS.search(w.text):
                again.append((w, (left, top, left + width, top + height)))
        words.append(w)
    for (w, _), (text, c2) in zip(again, _reread_many(img, [box for _, box in again])):
        text = _strip_edges(text)
        first_ok = well_formed(w.text) and not _SIGN_IN_DIGITS.search(w.text)
        # The digits-only read wins only if it found as many characters as the first read had (a dropped digit
        # would be a wrong number) and it's at least as sure.
        if well_formed(text) and c2 > 0 and len(text) >= len(w.text) - 1 and (not first_ok or c2 > w.conf):
            w.text, w.conf, w.reread = text, c2, True
        elif not first_ok:
            w.malformed = True
        # else: the first read was well-formed and the re-read was no surer: kept, listed as low confidence
    return (img.height * scale, words, angle)
