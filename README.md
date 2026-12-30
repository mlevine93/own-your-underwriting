# Own Your Underwriting

[![tests](https://github.com/mlevine93/own-your-underwriting/actions/workflows/test.yml/badge.svg)](https://github.com/mlevine93/own-your-underwriting/actions/workflows/test.yml)
[![License: AGPL v3](https://img.shields.io/badge/license-AGPL--3.0-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue.svg)](pyproject.toml)

Free, open-source rent roll and T-12 cleanup for multifamily underwriting: every number traced to the cell it came from.

**Drop in a rent roll and a T-12. Get back one clean, standardized workbook. Anything it can't read with confidence is flagged, never guessed.**

![Review screen on the Larkspur Flats sample deal: two T-12 lines no rule recognizes are flagged, mapped by hand, and the flags clear on Recheck. NOI stays 487,916.](docs/media/demo.gif)

*The sample deal, with two T-12 lines renamed so no rule knows them. Both get flagged instead of guessed. Pick a category, press Recheck, the flags clear and NOI still ties at 487,916.*

- **Same file, same answer.** Plain, readable rules, and anything it isn't sure about is flagged, not guessed.
- **Your files are never stored.** Processed in memory and thrown away.
- **Runs on your own computer.** The deal file never has to leave your machine.
- **Accuracy numbers in the open,** misses included: [docs/ACCURACY.md](docs/ACCURACY.md).

Free and open source. Run it yourself, or use the hosted version (coming soon; how it works: [docs/HOSTED.md](docs/HOSTED.md)).

## Try it in two minutes

You need Python 3.11 or newer and git.

```bash
git clone https://github.com/mlevine93/own-your-underwriting.git
cd own-your-underwriting
pip install .
oyu --rent-roll samples/larkspur-flats-rent-roll.xlsx --t12 samples/larkspur-flats-t12.xlsx --as-of 2026-11-30 --out underwriting.xlsx
```

That runs the made-up 48-unit sample deal and writes `underwriting.xlsx`. You should see NOI (T-12) of 487,916 and "0 errors, 1 warning". The warning is on purpose: the sample T-12's last month of rent runs 5.6% above what the rent roll's leases pay, which is exactly the gap an analyst should look at. Swap in your own files when you're ready. More ways to run it (web app, Docker) are [below](#run-it).

## Accuracy so far

Scored by `python scripts/coverage.py` on 10 synthetic files shaped like Yardi, RealPage, Entrata, AppFolio and ResMan exports. CI re-runs it on every change.

| | First run | Today |
| --- | --- | --- |
| T-12 lines mapped to the right category, no flag | 114 of 145 (78.6%) | 145 of 145 |
| Rent roll headline numbers right | 23 of 35 | 35 of 35 |
| Wrong numbers with no flag (silent errors) | 2 rent rolls | 0 on these 10 files |
| Real property files tested | 0 | 0 so far |

New files find new misses. A Dec 8, 2026 review on fresh made-up files found six more kinds of wrong number with no flag (T-12 months printed newest-first, "Not Occupied" and "Pre-Leased" counted as occupied, "Reserved Parking" pushed below NOI, a handful of lines in the wrong expense bucket, no as-of date read from the file, and lumpy bills like insurance skewing the T-3). All six are fixed and each one is now a test. When the next one turns up, it gets listed in [docs/ACCURACY.md](docs/ACCURACY.md) the same way.

The honest catch: the same person built the test files and wrote the fixes, so a perfect score proves the fixes work on these versions of the shapes, not on your exports. Real beta files will be scored the same way and added to [docs/ACCURACY.md](docs/ACCURACY.md), good or bad. We haven't run any other tool on these files, so we don't claim to be more accurate than any of them.

## What it does

Give it a rent roll and a T-12 (Excel, CSV, or a text-based PDF printed from the property-management system). It handles common export shapes: title rows, two-row and merged headers, one row per lease charge, floorplan subtotals, status codes like Notice-Unrented, 13 or 24 month columns, losses printed as positives, and statements with no section headers. Real exports vary; anything it can't read with confidence is flagged. PDFs are read from the text and its position on the page; scanned PDFs are read with OCR on your computer if you install the free Tesseract program. See [PDFs](#pdfs) below. It gives you back one workbook:

| Tab | What's in it |
| --- | --- |
| Summary | Property name, rent roll as-of date and T-12 period up top; units, occupancy, market vs in-place rent, loss-to-lease, income, expenses, NOI (T-12 and T-3 annualized), per-unit numbers; subsidized/affordable units and market-rate-only rents when the rent roll has them |
| Deal Summary | One page: the file's numbers, pricing and going-in cap, value at your target cap rate, debt, and base vs downside returns. Every line links to the tab that works it out |
| Quick Underwrite | Type a price and loan terms: cap rate, price per unit, LTV, debt yield, DSCR, cash flow, and debt sizing (max loan by LTV, DSCR and debt yield). Inputs start blank; nothing is assumed |
| Pro Forma | Five years of NOI and cash flow, a sale at the end of year 5, IRR and equity multiple, plus value-add renovations, an exit cap sensitivity and a downside case |
| Unit Mix | Units, occupancy, size and rents by floorplan, with a total row |
| Rent Roll (clean) | Every unit in one standard layout, with its source row (and each lease charge, for charge-row rent rolls) |
| Lease Expirations | Occupied leases expiring by month from the as-of date, plus month-to-month |
| Operating Statement | The T-12 by month on one standard chart of accounts: income, expenses, NOI, T-12, T-3 annualized, per unit, % of income, and a tie-out to the file's own totals |
| T-12 (mapped) | Every line item, the category it went to, and why |
| Reconciliation | Rent roll vs T-12: GPR vs market rent, vacancy loss vs vacant units, non-revenue units |
| Flags | Everything a human should look at before trusting the numbers |
| Sources | How every summary number was computed and from which cells |
| Model Link | The key numbers in fixed rows with Excel names (`oyu_t12_noi` ...) so your own model can point at them ([docs/TEMPLATES.md](docs/TEMPLATES.md)) |

It's a live model, not pasted values. Every total, subtotal, average, NOI, T-3 annualization, occupancy figure, lease expiration count and tie-out is an Excel formula that points back at the two data tabs (Rent Roll (clean) and T-12 (mapped)). Move a line to another category, fix a rent, or change the as-of date, and the whole workbook updates. Blue = from your files, black = formula, green = link to another tab.

## The accuracy rules

1. **Every number traces to its source.** Numbers from your file carry their cell reference; counts, averages and totals show how they were computed and from which cells (Sources tab).
2. **Flag, never guess.** A line item it can't map, a status it doesn't recognize, or a total that doesn't add up goes on the Flags tab.
3. **Tie out to the file's own totals.** If the T-12 says NOI is X, the tool checks its mapped lines sum to X and tells you when they don't.
4. **Capex, reserves and debt service stay below NOI.** Always.
5. **Your files aren't stored.** Uploads are held in memory (up to 15 MB a file), never written to disk, and thrown away.

## Run it

On Windows without Python: download the installer (`OwnYourUnderwriting-Setup-<version>.exe`), double-click it, then open "Own Your Underwriting" from the Start menu. It installs for your user only (no admin rights) and opens the web app in your browser, running on your computer. See [docs/WINDOWS.md](docs/WINDOWS.md). Until releases are published, the installer is a build artifact of the "windows app" workflow.

With Python:

```bash
pip install .
oyu --rent-roll rent-roll.xlsx --t12 t12.xlsx --as-of 2026-11-30 --out underwriting.xlsx
```

Or the web app (with a review screen to fix flagged lines before you download):

```bash
pip install .
uvicorn oyu.web:app
# open http://localhost:8000
```

Or Docker:

```bash
docker build -t oyu .
docker run --rm -p 127.0.0.1:8000:8000 oyu
# open http://localhost:8000
```

`127.0.0.1` keeps the app reachable only from your own computer, not from others on your network.

Try it on the sample deal (a made-up 48-unit property) in `samples/`.

## Offering memos

Add `--om offering-memo.pdf` (or pick it on the web page) and the workbook gets a "Broker vs Actual" tab: the OM's units, occupancy, asking price, cap rates and financial summary as printed, each with its page and line, next to your rent roll and T-12, with the differences. Rules only, text PDFs only. Two different prices in one OM, or a broker column that doesn't add up, get a warning instead of a guess. Broker numbers never change yours.

Optional AI reader (self-host, your own Anthropic API key): add `--om-ai` and Claude also reads the OM, including facts buried in sentences ("this 48-unit community, built in 1998"). Install with `pip install "own-your-underwriting[ai]"` and set `ANTHROPIC_API_KEY` (or run `ant auth login`). The whole PDF is sent to Anthropic's API under your account. Claude has to give the page and the exact words for every value; code checks that those words are printed on that page and that the number is in them. Anything that fails the check is a warning, not a number. The rules reader goes first and wins; Claude only fills what it left blank. On a scanned OM nothing can be checked, so you get warnings with pages to look at, never values.

## Tax bills, insurance and loan quotes

Add `--tax-bill`, `--insurance-quote` or `--loan-quote` (text PDFs) and the workbook gets a "Quotes and Bills" tab: total tax, assessed value and millage; premium, insured value and deductibles; loan amount, rate or spread, interest-only years, amortization, term and the lender's limits. Each value shows its page and line, the input cell it belongs in, what that cell holds now, and whether they match. Nothing is typed in for you. A floating rate ("SOFR + 2.75%") is never read as a fixed rate, and two different totals on one bill get a warning instead of a pick. The self-host web page has the same three fields under the offering memo.

Add `--ar` with an A/R aging / delinquency report (.xlsx, .csv or text PDF) and the workbook gets an "AR Aging" tab: each resident's 0-30 / 31-60 / 61-90 / over-90 balance, current residents apart from past ones (what past residents owe is mostly a future write-off), and each current resident's balance next to the rent roll balance with a "Matches rent roll?" check. Every unit, section and grand total on the report is tied out; a total that doesn't tie is an error. Nothing on that tab feeds the model.

Add `--docs-ai` and Claude also reads them (your own API key, same setup and same page + quote check as `--om-ai`): terms written only in sentences, like a lender's quote letter, and scanned bills, which give warnings with pages to look at, never values. Each PDF is sent to Anthropic's API under your account.

### Your offer price and a 10-year forecast

In the web app, press "Build my offer". Type the returns you need and your assumptions, and it works backwards to the most you can pay, next to the asking price, with a 10-year forecast that changes as you type. Then one click for the workbook, memo or deck with those inputs in. Nothing is assumed for you, and it isn't a prediction: it shows what your inputs imply. On the command line: `oyu --export-inputs in.csv`, fill it in, then add `--inputs in.csv`. See [docs/OFFER.md](docs/OFFER.md).

## IC memo and deck

Fill in the yellow cells (price, loan, growth, exit cap) and save the workbook in Excel. Then `oyu-report underwriting.xlsx` writes an investment committee memo (Word and Markdown) and a PowerPoint deck next to it. Also on the web page. Every number is read from the saved workbook and shown with the cell it came from; a blank cell shows as a dash. The thesis, business plan and market sections are left for you to write: the tool adds no market data.

## Use it from Claude or ChatGPT

`pip install -e ".[mcp]"` adds `oyu-mcp`, a local MCP server: Claude Code, Cowork or Claude Desktop (or ChatGPT in developer mode) can underwrite a deal from your files, show the flags, remap T-12 lines, save your mapping and write the IC memo. The AI picks the files and reads back our numbers, each with its cell; the math is never AI, and error flags come first. The Claude plugin is in `plugin/own-your-underwriting/`. See [docs/CONNECTOR.md](docs/CONNECTOR.md).

## Share a file safely

`oyu-scrub rent-roll.xlsx t12.xlsx` writes copies with tenant names, emails, phones, IDs, notes and the property name taken out, and every number left exactly as it was (it re-reads the copy to check). Add `--shape-only` to also scale every dollar by one hidden factor and replace unit numbers, so the layout survives but no real rent or NOI does. Also on the web page. See [docs/SCRUB.md](docs/SCRUB.md).

## Review and re-map

In the web app, press **Review** instead of downloading straight away. You'll see every flag and every T-12 line the tool wasn't sure about, each with a category picker. Press **Recheck** to see the new tie-outs, then download the workbook. **Download my mapping file** saves your choices so the next upload maps those lines the same way.

## Use your own chart of accounts

```bash
oyu --export-mapping my-mapping.csv     # the built-in rules, as a CSV you can edit in Excel
oyu --t12 t12.xlsx --mapping my-mapping.csv --out underwriting.xlsx
```

### Let Claude sort the words (optional)

Off unless you turn it on, self-host only, with your own Claude API key. Tick "Let Claude sort the words" on the web page, or add `--labels-ai`. Claude reads the T-12 line names, unit statuses, charge codes and column headers, and says what each means. Only those words are sent to Anthropic's API, as printed: no dollar amounts, unit numbers, resident names or files. Your mapping file always wins, our rules back Claude up, and code still does every number and tie-out. Each answer that changes what our rules said gets a warning. Anything Claude isn't sure of, or that would change NOI (moving a line between income and expenses, one-time, below NOI), waits for you to pick. If Claude can't run, the deal runs on our rules and says so.

Download your mapping file afterwards (or `--labels-ai --export-mapping my-mapping.csv`) and use it on the next deal: words it answers aren't sent again.

A mapping file has three columns: `type,match,category`. `line` rows map one line item by name (`income_line` / `expense_line` only in that section), `status`, `charge` and `header` rows say what a rent roll word means (`status,turnkey,vacant`, `charge,resapt,rent`, `header,street rate,market_rent`), `account` rows map an account code, and `keyword` / `below_line` rows are matching rules checked top to bottom. If your file has keyword rows, they replace the built-in ones. The built-in rules live in [`oyu/coa.py`](oyu/coa.py).

## PDFs

Text-based PDFs (the kind you get from "Print to PDF" or a PM system's PDF export) go in the same way as Excel and CSV. The reader lines up columns from where the text sits on each page, drops the title and header repeated on every page and the "Page 2 of 3" footers, and reads all pages as one table. Each number points to its page, line and column, like `rent-roll.pdf p2!F14`.

What it flags instead of guessing: two numbers printed so close they run together, a value that lines up with no column, text printed on top of other text, pages with no text. Totals the file prints are tied out as usual, so a column it misreads shows up as a mismatch.

Scanned PDFs (a picture of the report, no text in it) are read with OCR on your own computer, once you install the free Tesseract program; nothing is uploaded. On a scan every total is tied to the cent, a rent roll's per-unit charge totals are checked, and anything OCR couldn't read cleanly is flagged instead of used. Without Tesseract a scan is refused, never guessed at. How it works, what it can't check, and how well it reads: [docs/SCANNED.md](docs/SCANNED.md).

What it refuses: password-protected files, and scans when Tesseract isn't installed. Export to Excel or CSV for those.

Tested so far on synthetic PDFs only (`scripts/make_pdf_samples.py`), not yet on real PM-system PDFs.

## How it compares

There are good paid tools for this (Radix Underwriting, formerly redIQ; CleanRoll; others) and a few other free repos. A side-by-side with sources, including where they're ahead of us today: [docs/COMPARISON.md](docs/COMPARISON.md).

## What's not in v1

Checked values from scanned OMs, the AI readers on the hosted version or the web page (command line only for now), portfolio deals on the hosted app. See [docs/ROADMAP.md](docs/ROADMAP.md).

## Tests

```bash
pip install -e ".[dev]"
pytest
```

The expected numbers in the tests are computed straight from the sample data in `scripts/make_samples.py` and `scripts/make_pms_samples.py`, never from the parser itself. `python scripts/coverage.py` scores the parser on the synthetic export shapes.

## Changes

See [CHANGELOG.md](CHANGELOG.md).

## License

[AGPLv3](LICENSE). Use it, change it and self-host it for free. If you offer a modified version to others over a network, you must publish your changes. A commercial license is available for teams that want to embed it or keep changes private: see [COMMERCIAL.md](COMMERCIAL.md).

Contributions: see [CONTRIBUTING.md](CONTRIBUTING.md). Outside pull requests will need a signed [Contributor License Agreement](CLA.md) (draft, not in effect yet).

## Who built it

Built by [Mack Levine](https://mackloganlevine.com), who spent about a decade in institutional multifamily (acquisitions, JVs, preferred equity, asset management and dispositions). He builds with AI and doesn't hand-code.

Want it set up for your team or wired into your own model? [Get in touch](https://mackloganlevine.com/#hi).
