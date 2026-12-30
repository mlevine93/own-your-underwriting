# Scanned PDFs (OCR)

A scanned rent roll, T-12 or A/R aging is a picture of a report: no text in it, just pixels. Own Your Underwriting reads
those with OCR (optical character recognition) on your own computer. Nothing is uploaded anywhere: the page image goes
to the OCR program through a pipe and the words come back the same way. Nothing is written to disk.

## What you need

- The free OCR program **Tesseract** (Apache-2.0).
  - Windows app (the installer): nothing to do. Tesseract comes inside the app (`tesseract` folder in the install
    folder, English only, its license notices in `tesseract\doc` and `TESSERACT-NOTICE.txt`).
  - Windows with Python: install it from the UB Mannheim build (github.com/UB-Mannheim/tesseract/wiki), keeping the
    default folder (`C:\Program Files\Tesseract-OCR`). The app finds it there.
  - Mac: `brew install tesseract`
  - Linux: `sudo apt install tesseract-ocr`
  - Somewhere else: set `OYU_TESSERACT` to the full path of the program.
- `pypdfium2`, which turns each PDF page into an image. It's installed with Own Your Underwriting.

Without Tesseract, a scanned PDF is refused with a message that says so, the same as before. The in-browser "try it"
page can't run OCR; the installed app and the command line can.

Nothing else changes: upload the scan where you'd upload the Excel or PDF export (`oyu rent-roll.pdf t12.pdf`, or the
web page; the self-host page says "text or scanned", the hosted page still asks for text PDFs). A PDF with some scanned
pages and some text pages works too; only the scanned pages go through OCR. Pages are read side by side, one Tesseract
per CPU core (up to 8), so a 21-page scanned rent roll takes about 20-30 seconds on a 4-core machine instead of ~80.
The web page re-sends files on each step (it stores nothing), so a scan is read again when you download the workbook.

## How it reads a scan

1. Each page is rendered at 300 dpi in gray.
2. It's cleaned up: scanner specks removed (a small median filter), the page straightened (the tilt that makes the text
   rows straightest), and ruled lines painted out (a header underline touching the first row garbles it).
3. Tesseract reads every word with its position and how sure it is (0-100), using local (Sauvola) thresholding, which
   copes with gray, uneven scans.
4. Any number Tesseract was unsure of, or that isn't shaped like a printed number (`$,597.93`, `13.073.06`), is read
   again with Tesseract told to expect only digits and number marks.
5. The words go through the same layout as a text PDF (oyu/pdf.py): lines, columns from the gutters between them, page
   titles and footers dropped (on a scan, "the same" title is matched loosely, since OCR reads it a bit differently on
   each page). A faint one- or two-character mark that sits between columns is taken for a speck and left out.
6. Each amount is checked against the rest of its column. On a blurry scan a comma and a period look alike, so
   `22.100.00` turns up in a column printed `1,234.56`. The column's own format then says what the punctuation must be
   (two decimals: the last two digits are cents; none: every separator is a thousands comma). The digits are kept
   exactly as read; only the punctuation is redone, and the cell is counted as low confidence. A value that doesn't fit
   its column at all is left as text, so it's flagged as unreadable instead of used.

## Never a silent wrong number

OCR misreads digits. Here's what stops a misread from getting into your numbers quietly:

- **Totals tie to the cent.** On a scan a $1 gap is a misread digit, not rounding, so every tie-out uses a half-cent
  tolerance instead of $1: each T-12 line's months against its Total column, total income, total expenses and NOI,
  the rent roll's market rent and rent totals.
- **Per-unit charge totals.** A rent roll with one row per lease charge prints a "Total" line under each unit. The
  charges must add up to it (this check runs on every rent roll now, text or scan), so a misread rent is an error on
  that unit.
- **Unreadable is unreadable.** A value OCR couldn't read cleanly stays text; the parsers count it as unreadable and
  raise an error on that line or unit.
- **Status words.** A status one or two letters off a known word ("Occupred") is read as that word, and every one is
  listed in a warning so you can check it (and fix it on the review screen).
- **A warning on every scan** says which pages were OCR'd, how many values were low confidence (with the first cell),
  how many couldn't be read, and, plainly, that values no printed total covers (dates, unit numbers, square feet,
  deposits) can't be checked that way.

## Fixing misreads the report itself proves (oyu/scanfix.py)

A printed report repeats its numbers: each T-12 line's months add up to its Total column, and each section's lines add
up to its TOTAL row, month by month. When OCR misreads a digit, both checks miss by the same amount, so the right value
is pinned down twice. On a scan (never on a typed file or a text PDF) the reader changes a value only when:

- the totals leave exactly one value for that cell (the line and the column agree, or every other line or column in
  its section already ties), and two misreads that could trade places are left alone;
- the new value is within one character of what's on the page, after look-alikes (§ or S for 5, O for 0, l or I for 1);
  two for a cell OCR couldn't read as a number at all. A cell read as a number is compared as printed, with cents (512.5 was 512.50 on the page);
- after the changes, each changed cell's line or column ties to the cent; otherwise the whole section goes back to
  what was read.

Every change is a warning on that line (cell, text as read, value used), and a summary says how many. Anything the
totals can't prove stays as read and stays an error.

**Second looks (T-12).** If a section still doesn't add up after that, OCR looks again at every number in the lines
and columns that are off, six ways: the same spot as is, drawn twice as big, softened, with bolder strokes, with
thinner strokes, and as is with any character allowed (a faint 5 often reads as '§' or '$', which a digits-only read
drops: '$50.00' is 550.00, '§,713.27' is 5,713.27). These readings are only candidates. One is used when, with it, a
line or column that was off ties to the cent; it's the only set of readings (up to three cells) in that line or column
that does; and it doesn't break a check that tied before. The totals never fill a cell in on their own here: on the
rough Wrenfield T-12 that made wrong changes, because a section with many misreads can add up more than one way. The
warning marks each such value "(read again)". This needs the PDF in memory while the file is read, as before; nothing
is written to disk. It adds a few seconds, only on a scanned T-12 that doesn't add up.

The rent roll gets the same treatment where it can be proven:

- **Charges.** A unit whose charges miss its Total line: if exactly one cell (a charge or the Total) can be one
  character off and make it tie, that value is used ('3' read for vtrash 30). If two could, nothing changes and the
  unit stays an error.
  Still off after that, OCR takes a second look at the unit's charges and Total (as on the T-12): a set of readings
  (up to two cells) is used only if it's the only one that makes the unit tie (petrent '38' is 35.00 on a second look).
- **Status words.** A status with scanner dirt stuck to its front ('486Occupred') is read as the status it's spelled
  like, and a blank status whose word ran into the cell before it ('980 §«=6— Occupied' under Sq Ft) is taken from
  there. Both are warnings.
- **Unit numbers.** On a rent roll sorted by unit number, a unit that breaks the order ('102' between 5101 and 5103, or
  1206 twice after 1204) is renumbered only when exactly one ascending numbering fits the units on either side, is
  not used elsewhere, and is one character from the page. Every renumbered unit is listed. Anything else keeps the
  out-of-order error.
- **A/R aging.** Each charge row's buckets add up to its Total Unpaid (and that plus prepaid to its Net), each unit's
  charge rows add up to its "Total <unit>" line, and those add up to the section total, so the same rules apply at
  both levels. A unit number printed differently on the resident line and its total line ('102' / 'Total 5102') is
  treated as one unit: the reading shaped like the other unit numbers is used, and if both are ('7206' / '7306') the
  resident line's is kept and both are named in a warning.
- **Market rent.** Market rent is set by floorplan, so a market rent that no other unit of its floorplan shows twice
  is listed in a warning ("a digit may be misread"). It's flagged, never changed.

What isn't covered: a misread lease date, square footage or unit number can't be caught by a total. Those carry the
warning above. If a scan is rough, ask for the Excel or text-PDF export; it's always better.

## How well it reads

Measured on our own synthetic files (`tests/test_ocr.py`), not yet on real scans:

| File | Scan | Result |
| --- | --- | --- |
| Larkspur Flats rent roll (48 units) | office scan, 200 dpi | every metric exact, no errors |
| Larkspur Flats T-12 | office scan, 200 dpi | every line and total exact, NOI ties |
| Wrenfield Commons T-12 (82 lines) | office scan, 200 dpi | 76+ of 82 lines exact; every miss is an error on that line |
| Wrenfield Commons T-12 | rough scan, 110 dpi, blurred | all 82 lines exact after the clean-up (39 as read); 67 misread month cells fixed from the report's own totals and OCR's second looks, none wrongly; NOI matches the owner's to the cent (82% off as read; about 1% low before second looks); no errors left |
| Wrenfield Commons rent roll (216 units) | rough scan, 110 dpi, blurred | all 216 units counted (213 as read; 18 unit numbers renumbered, 2 left misnamed and flagged); 200 of 200 occupied units; 31 charges fixed from their unit's Total line (27 with a second look), none wrongly; in-place rent $10 from the owner's (one unit's misread, an error; about 1% low before); every misread rent is an error on that unit, every misread market rent is in the floorplan warning |
| Wrenfield Commons A/R aging (48 residents) | rough scan, 110 dpi, blurred | every bucket, current, past and grand total matches the owner's file (net 7% low as read); 38 misreads fixed from the report's totals; one unit number ('7206' / '7306') named in a warning |

The rough-scan numbers above are on Ubuntu's Tesseract 5.3.4. Other Tesseract builds read the same rough page a little
differently (not a setting we control: the cleaned-up page Tesseract binarizes is identical, the words it reads differ).
On the Windows builds (5.0 to 5.5.3, what the Windows app bundles) and Tesseract 5.5.1+ on Linux, the clean-up (before
second looks) fixed about 20-26 T-12 cells instead of 33, so some lines and NOI stayed off, each an error; the rent
roll still has all 216 units. One market rent misread as another rent its floorplan really has (B1 Reno 1,810 read as 1,820) can't be seen
by the floorplan check; the file's total market rent not tying is the error that flags it. What holds on every build
(tested): no right number is changed, every changed number is the owner's, and every number still wrong is in an error.
`tests/test_scanfix.py` checks those on any build and the 5.3.4 quality numbers only where `OYU_OCR_REFERENCE=1`
(Linux CI).

The office scans come from `scripts/make_scan_samples.py` (tests/fixtures/scan/); the rough ones from
`scripts/make_deal_package.py`. A real scan at 300 dpi should read at least as well as the office scans.

## Speed

About 4 seconds a page for a dense page on a laptop-class CPU (a 3-page T-12 in ~12 seconds, a 21-page rent roll in
under a minute). Second looks on a rough T-12 that doesn't add up take about 10 seconds more on 4 cores. Text PDFs and Excel files are unaffected.

## Optional: AI

The AI readers (`--om-ai`, `--docs-ai`) already accept scanned offering memos and bills, with warnings only (a scan has
no text to check a quote against). An AI reader for scanned rent rolls and T-12s isn't built; if it comes, it'll be
opt-in, use your own API key, and say where the file goes, like the others.
