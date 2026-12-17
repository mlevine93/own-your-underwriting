# Sample files: where every made-up deal file lives

Every property, person, company and number below is invented. No real deal data is in this repo (CLAUDE.md rule 5).
Each set is built by a script, and its right answers (`expected.json`) come from the script's own data, never from our parser.

One portfolio set (Calder Valley, three properties) is below; every other set is one property. Portfolio deals: [PORTFOLIO.md](PORTFOLIO.md).

## The sets

| Set | Units | What's in it | Built by | Grade | Use it for |
|---|---|---|---|---|---|
| Office scans (`tests/fixtures/scan/`) | 48 / 216 | 200 dpi picture-only copies of the Larkspur rent roll and T-12 PDFs and the Wrenfield T-12, for the OCR reader; answers are the source files' expected.json | `scripts/make_scan_samples.py` | B: a normal office scan | OCR tests |
| Calder Valley Portfolio (`samples/calder-valley-portfolio/`) | 272 (120 + 64 + 88) | Three fictional properties in three export shapes: one rent roll holding two properties under `Property:` headings with a Grand Total, a CSV with a Property column and status codes, an owner package with one T-12 per sheet plus a Consolidated sheet; `ANSWER_KEY.md`. Other shapes of the same data (all in one CSV, stacked T-12s, a Grand Total $100 off) in `tests/fixtures/portfolio/` | `scripts/make_portfolio_samples.py` | B: real export shapes, simpler line items than Wrenfield | Portfolio tests (`tests/test_portfolio.py`), portfolio demos |
| Hollis Park (`samples/hollis-park/`) | 96 | One rent roll that prints Prior Rent and Lease Type (plus move-in, lease start/end, concession, balance, notice and pre-leased statuses), so trade-outs are real; `expected.json` has the new / renewal trade-outs worked out by the generator | `scripts/make_tradeout_sample.py` | B: one clean export | Trade-out and analytics tests (`tests/test_analytics.py`), trade-out demos |
| Wrenfield Commons (`samples/wrenfield-commons/`) | 216 | Rent roll with lease charges (xlsx + pdf), owner's 12-month statement (xlsx + pdf), A/R aging (xlsx + pdf), 10-page broker OM (pdf), scanned copies of the rent roll, T-12 and A/R, `ANSWER_KEY.md` | `scripts/make_deal_package.py` | A: looks like a real marketed deal | Demos, videos, the site, anything an analyst will look at closely |
| Larkspur Flats (`samples/`) | 48 | Rent roll (xlsx), T-12 (xlsx + csv); printed PDFs in `tests/fixtures/pdf/`; a 4-page OM in `tests/fixtures/om/`; tax bill, insurance and loan quotes in `tests/fixtures/intake/` | `scripts/make_samples.py` (+ `make_pdf_samples.py`, `make_om_samples.py`, `make_intake_samples.py`) | B: clean and quick to read, too tidy to pass for real (one row per unit, "Resident 002" names, round numbers) | The 60-second demo, the try-it page, most tests |
| Birch Hollow (`tests/fixtures/pms/`) | 24 | One property written as 5 rent rolls + 5 T-12s, each shaped like a different property-management export | `scripts/make_pms_samples.py` | Test file: each isolates one export quirk | Parser tests, `scripts/coverage.py` |
| Juniper Court (`tests/fixtures/edge/`, `tests/fixtures/pdf/`) | 16 | Cover sheet, subtotal rows with a recap block, future residents and MTM leases; two as PDFs | `scripts/make_edge_samples.py`, `make_pdf_samples.py` | Test file | Edge-case tests |
| Alder Commons (`tests/fixtures/subsidy/`) | 12 | Section 8 / LIHTC / HAP units three ways | `scripts/make_subsidy_samples.py` | Test file | Subsidy tests |
| Firm model templates (`tests/fixtures/templates/`) | n/a | Four made-up acquisitions models to fill (inputs + rent roll tab + T-12 drop + formula summary; one-page T12 / T3 / Pro Forma; category-by-month history; a template carrying its own OYU Map sheet), with hand-written maps in `expected.json`. No deal data in them, only a fake "last deal" to be cleared | `scripts/make_template_samples.py` | Test file | Template fill and map helper tests (`tests/test_fill_tables.py`) |
| Cedarline Court (`tests/fixtures/ar/`) | 14 residents | A/R aging two more ways: a one-row-per-resident delinquency CSV ("$" text, a credit as a negative balance, no prepaid column) and a sectioned Excel report (91-120 and over-120 columns, subtotals); plus a copy with a total that no longer ties | `scripts/make_ar_samples.py` | Test file | A/R reader tests (`tests/test_ar.py`) |
| Riverbend market (`tests/fixtures/market/`) | n/a | Made-up public-data answers (Census geocoder, ACS, BLS, county permit files, HUD FMR, FRED) for a county that doesn't exist (FIPS 99001), and two market exports in the shape firms download from paid services (quarterly CSV with a forecast row, annual xlsx with points and a Forecast heading); our own column wording, no vendor files or branding | `scripts/make_market_samples.py` | Test file | Market data tests (`tests/test_market.py`) |

## Wrenfield Commons: what's planted in it

The files tie to each other the way a real package does, with the usual problems left in for the tool (and an analyst) to catch.
`samples/wrenfield-commons/ANSWER_KEY.md` has the numbers; the short version:

- Rent roll: one row per charge code (rent, utility billing, valet trash, technology package, pets, parking, washer/dryer, storage,
  month-to-month fees, concessions, an employee credit), a future-residents section that repeats 6 units, totals and summary blocks
  at the bottom, model / down / employee units, 10 leases past their end date, balances and prepaids.
- T-12: GL account numbers, section subtotals, an insurance claim and the storm repairs it paid for, a February tax accrual true-up,
  a unit that went down in September, lumpy bad-debt write-offs, capex / reserves / interest / asset management / depreciation below NOI.
- A/R aging: current, notice and past residents with charge-code lines and 0-30 / 31-60 / 61-90 / over-90 buckets; every current
  resident's balance matches the rent roll.
- OM: the broker's "T-12 Adjusted" NOI is higher than the owner's T-12 (bad debt "normalized", storm repairs removed but the insurance
  claim that paid for them left in), occupancy counts the model, down and employee units, and Year 1 taxes aren't reassessed to the sale price.
- November on the T-12 ties to the rent roll: gross potential rent = market rent, vacancy = vacant units' market rent.

What our tool reads today (all covered by `tests/test_wrenfield.py`): the Excel and PDF rent rolls and T-12s read exactly; the OM's
facts and both broker columns read; the insurance claim is flagged and left unmapped; the NOI and occupancy gaps are flagged.
The A/R aging reads too (Excel and PDF, `--ar` / the self-host "A/R aging" field): all 48 residents, every unit and section
total tied, and all 37 current balances match the rent roll (`tests/test_ar.py`). Uploading it in the rent roll slot is an error.
The scanned copies read with OCR when Tesseract is installed (`tests/test_ocr.py`): they're rough on purpose
(110 dpi, blurred), so OCR misreads plenty, and every misread T-12 line or rent is flagged. Not read yet:
the bedroom mix (this rent roll's unit types don't say bedrooms; the OM does).

## Copies and old outputs in the project folder

Not in the repo; these sit in the shared project folder.

| Path | What it is | Status |
|---|---|---|
| `marketing/video/larkspur-flats-rent-roll.xlsx`, `larkspur-flats-t12.xlsx` | Copies of `samples/` | Same bytes as the repo today |
| `marketing/video/larkspur-flats-t12-two-unknown-lines.csv`, `gate1/demo-t12-two-unknown-lines.csv` | Larkspur T-12 with two lines renamed so they don't map (for the review-screen demo) | Still valid |
| `audit/make-audit-test-files.py` | Throwaway toy T-12s from the Dec 8 audit | Superseded by the fixtures above; don't use for demos |
| `phase0/maple-court-underwriting.xlsx` | An output workbook from v0.1 | Old output; its input files no longer exist |
| `keep-going-2026-12-11/`, `live-workbook/`, `website/try-page/`, `ops/merge-check-2026-12-09/`, `research/rediq-comparison/`, `ic-memo/` | Output workbooks, memos and decks made from Larkspur at the time | Old versions of the output; rebuild from the current code before showing them |
| `sample-deals/` | Wrenfield Commons package, its answer key, and the workbook our tool makes from it | Current |
