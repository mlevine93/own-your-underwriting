# Changelog

## 0.3.0 (unreleased): first public release

The first tagged release. Earlier versions (0.1.0 and 0.2.0) were private and never tagged; what they added is folded in here.

### Use it from Claude or ChatGPT
- `oyu-mcp` (optional extra `.[mcp]`): an MCP server so Claude Code, Cowork, Claude Desktop or ChatGPT can run the tool. Tools: underwrite a deal from file paths (rent roll, T-12, plus optional OM, A/R aging, tax bill, insurance and loan quotes), review flags, remap T-12 lines and unit statuses, save the mapping, and write the IC memo and deck. Every number comes back as our code computed it, with the cells it came from; error flags come first. A workbook is never overwritten. ChatGPT mode (`--http`) takes attached files in memory and reads only folders you allow. Two Claude plugins: `plugin/own-your-underwriting/` (one skill that runs the `oyu` command; the one for Claude's plugin directory) and `plugin/own-your-underwriting-mcp/` (the MCP server plus the same kind of skill). See docs/CONNECTOR.md.

### Read messy exports
- Rent rolls and T-12s from Excel or CSV, in common property-management export shapes: title rows, two-row and merged headers, one row per lease charge, floorplan subtotals, future-resident sections, compound statuses like Notice-Unrented, 13 or 24 month columns, losses printed as positives under "Less:", and T-12s with no section headers.
- Anything it can't read with confidence goes on the Flags tab instead of being guessed.
- Picks the sheet that holds the rent roll, so a cover or report-info sheet in front is skipped. Subtotal rows named after a floorplan or building ("A2 Subtotal", "Building 1 Total") aren't counted as units. Future-resident and applicant rows listed under a unit aren't counted twice. "MTM", "M-T-M", "Mo-to-Mo" and "Month-to-Month" lease ends count as month-to-month.
- More status words: Offline, Rehab, Renovation and Staff are non-revenue; Make Ready, Empty and Unoccupied are vacant; one-letter codes (C, O, V, M, D, E) are read when they are the whole status.
- Rent roll tie-out now checks unit count, occupied, vacant, market rent and in-place rent against every total the file prints: a recap block above the header and the total row. Counts must match exactly, money within $1. Two printed totals that disagree with each other get a warning.
- Juniper Court test files for these shapes (`scripts/make_edge_samples.py`, `tests/fixtures/edge/`).
- Subsidized and affordable units (Section 8, vouchers, HCV, HAP, LIHTC, AMI set-asides, project-based and similar) are flagged from a subsidy/program column, the status text, or HAP charge codes. Plain word rules, no AI. The Summary adds subsidized unit count and rents, plus in-place rent and loss-to-lease for market-rate units only, so program rents aren't read as market rents. HAP charges count as rent. A program label it doesn't recognize gets a warning instead of a guess. Alder Commons test files (`scripts/make_subsidy_samples.py`, `tests/fixtures/subsidy/`).
- A report title sitting right on top of the header row ("Rent Roll") is no longer glued onto every column name. Before, on a one-row-per-charge rent roll this could hide the charge layout and read every unit as vacant with no rent, with no error. A blank row above the header is no longer read as a second header line.
- Fixes from the Dec 8 audit, each a wrong number that used to come out with no flag: T-12 month columns printed newest first are read oldest to newest (so T-3 is the latest 3 months); "Not Occupied", "Non-Occupied" and "Pre-Leased" units count as vacant; "Reserved Parking" stays in income; payroll, sales/franchise tax, water heater, vehicle, security deposit and common area cleaning lines go to the right category.
- The rent roll's own "as of" date is read from its title rows ("Rent Roll as of 11/30/2026", "As Of = 11/30/2026", "Rent Roll - November 30, 2026"). A date you enter still wins, with a warning if the file says otherwise; no date at all gets a warning that today is used. The date used is shown on the Summary and the review screen.
- A T-12 line whose last 3 months are far from its 12-month pace (an insurance bill paid once, a one-off repair) gets a warning, since T-3 annualized multiplies it by 4.
- Concessions on the rent roll: a recurring concession column ("Concession", "Recurring Concession", "Rent Discount" and similar, exact header names only) or concession charge codes (CONC, Move-In Special, Free Rent, Promo...) on a one-row-per-charge rent roll. The Summary adds units with a concession, monthly concessions, effective rent (in-place less concessions), average effective rent and concessions as a % of in-place rent, all as formulas; the clean rent roll tab gets Concession and Effective rent columns. Concession codes no longer count as "other charges". A concession over half the rent gets a warning (it may be a one-time amount); one on a vacant unit is left out with a note. On a one-row-per-charge rent roll, other monthly charges (RUBS, pet, parking...) in total and per occupied unit. Seven new Model Link keys at the end.
- Unit mix by bedroom count: Studio, 1, 2, 3 and 4+ bed rows on the Unit Mix tab (units, % of units, occupancy, average sq ft, market and in-place rent), as formulas off new Beds / Baths columns on the clean rent roll. Counts come from a beds/baths column (exact header names) or the floorplan name ("1x1", "2 BR / 2 BA", "2 Bed 1 Bath", "1/1", "Studio"). A plan code like "A1" says nothing, so those units go under "Not shown" with a note; a junior one-bedroom is never assigned. When every unit has a count, the Summary adds total bedrooms and market rent per bedroom. Seventeen new Model Link keys at the end.
- Lease expirations in dollars: the Lease Expirations tab adds the in-place rent rolling each month, its % of in-place rent and a running %, with a total that must tie to in-place rent. Below it, the expired row is split into leases marked month-to-month and leases past their end date (holdover), with counts and rent. The Summary adds leases and rent expiring in the next 12 months, that rent as a % of in-place rent, and the % of rent that's month-to-month or past lease end. All formulas, so changing the as-of date re-buckets the dollars too. Four new Model Link keys at the end.
- Rent trade-outs: leases that started in the last 90 days, split into new leases and renewals, each with a count, average rent, and trade-out against the rent on the lease before (average $ per lease and %). New vs renewal comes from a lease type column ("New Lease", "Renewal"), or else a move-in date more than 31 days before the lease start means a renewal. The prior rent comes from a prior/previous rent column. Exact header names only, so "Prior Balance" or "Move In Special" is never read as these, and "Previous Rent Amt" is no longer mistaken for the rent column. Leases that say neither new nor renewal are listed on Flags and left out of the split. Summary formulas, new clean rent roll columns (Move-in, New / renewal, Prior rent, Trade-out) and twelve Model Link keys at the end.
- Lease date checks. Each problem is a warning naming the cell to fix; nothing is changed or dropped:
  - a lease end on or before its start
  - a year that's almost surely a typo (before 1980, or more than 10 years past the as-of date)
  - a lease over 36 months
  - a move-in more than a month after the lease start
  - a vacant unit with a resident whose lease runs past the as-of date

  Occupied units whose lease starts after the as-of date (usually an early renewal) get one info note. The clean rent roll gets a "Lease date check" column, and the Summary counts units with an issue.
- Big rent roll vs T-12 gaps are now errors, not warnings. A reconciliation gap of more than 3x its tolerance (`BIG_GAP_MULTIPLE` in reconcile.py; for example GPR or net rental income off by more than 15%, or vacancy off by more than 15 points) usually means the two files aren't the same property, units or period. The flag says so, and the Summary's error count shows it. Smaller gaps stay warnings.
- 5-year pro forma tab: year 1 is the Quick Underwrite T-12 column (with your tax, insurance and management changes). Type income and expense growth, an exit cap, selling costs, closing costs and capital spending by year; price, loan, rate and amortization come from the Quick Underwrite tab. Out come five years of NOI and cash flow, a sale at the end of year 5 on year-6 NOI with the loan paid off, unlevered and levered IRR, equity multiple and year-1 cash-on-cash. All live formulas. Nothing is assumed: blank growth is flat, and returns stay blank until there's a price and an exit cap.
- Debt sizing on the Quick Underwrite tab: type your lender's max LTV, min DSCR and min debt yield, and get the biggest loan each allows, the lowest of them, which limit binds, and how far your loan is over or under it. DSCR is sized on net cash flow after reserves at your rate and amortization (interest-only if amortization is blank); debt yield on underwritten NOI. A limit left blank is skipped, not treated as zero.
- Value-add renovations on the Pro Forma tab: type units renovated per year, cost per unit, monthly rent premium and how many months of premium the renovation year earns. Renovation cost goes into capital spending (below NOI); the added rent goes into total income and carries into the year-6 NOI behind the sale. A check says if you renovate more units than the rent roll has. Blank inputs add nothing; downtime during the work isn't modeled, and the tab says so.
- Exit cap sensitivity on the Pro Forma tab: type a step (say 0.25%) and see levered cash flows, IRR and equity multiple at your exit cap and two steps either side. Only the sale price changes per row. Blank step = no table.
- Downside case on the Pro Forma tab: type extra income loss (vacancy, bad debt, concessions) as a % of income, changes to income and expense growth, and a change to the exit cap. The five years rerun and show the downside levered IRR, equity multiple and lowest DSCR next to the base case. Reserves, capital spending, renovations and debt service stay as in the base case. Blank shocks = same as the base case.
- Deal Summary tab, second in the workbook: one page with the file numbers (units, occupancy, in-place rent, NOI, flags), pricing and going-in cap, value at your target cap rate, debt (LTV, debt yield, DSCR, max loan and binding limit), base and downside returns. Every line links to the tab that works it out; only the value at your target cap is computed here. Blank inputs leave lines blank.
- Rent roll numbers that can't be read (like "1,2OO" with a letter O) are now error flags naming the cell, the same as on the T-12. Before, sq ft dropped out silently and rents showed up only as "missing".

### Portfolio deals (Dec 16, 2026)
- Several properties bought together: `oyu-portfolio` and the self-host page `/portfolio`. Each property is underwritten on its own, then rolled up into one live workbook: a Portfolio tab (one column per property plus the total), the price and loan split by NOI or units (or a price you type per property), a combined pro forma with one loan and a sale, and each property's own workbook alongside. See [docs/PORTFOLIO.md](docs/PORTFOLIO.md).
- Files that hold several properties are split: `Property:` heading rows, a Property column, or one sheet per property. Every cell keeps its original reference. A Grand Total row or a Consolidated statement must tie to the properties added up, else an error flag.
- Rent rolls pair with T-12s by the property name the files print, never by upload order; anything unpaired is flagged.
- The IC memo, deck and saved deals read the portfolio workbook (a "Properties in the portfolio" section and slide).
- Calder Valley Portfolio sample: three fictional properties in three export shapes, with an answer key (`scripts/make_portfolio_samples.py`).

### Offering memos: Broker vs Actual (Dec 15, 2026)
- `oyu ... --om om.pdf` and an "Offering memo" field on the web page read a text-PDF OM or broker package with plain rules: units, year built, rentable sq ft, occupancy, asking price, price per unit / sq ft, in-place and pro forma cap rates, and the broker's financial summary by column (T-12 as reported, Year 1 pro forma...). Each number keeps its page and line.
- A new "Broker vs Actual" tab shows them next to your rent roll and T-12 (live links), with the differences, plus the cap rate on the asking price at your own T-12 NOI. The IC memo and deck get a matching section and slide.
- Warnings, never changes: the OM's T-12 NOI differs from yours, its occupancy or unit count differs from the rent roll, a broker column doesn't foot, or the OM prints two different values for one fact (left blank).
- Test OMs: `scripts/make_om_samples.py` (synthetic, our own layout).
- The IC memo and deck also pick up the new Deal Summary rows: sources and uses, interest-only years, refinance.
- The memo and deck carry the price x exit cap grids (levered IRR and equity multiple) once both steps are typed, on a "Sensitivity" slide next to the exit cap table. Value-add rows show only when one has a value.
- The memo and deck show the GP / LP waterfall (LP and GP IRR, LP multiple, promote) once an LP share is typed, and the value-add renovation premium rows when the workbook has them. The exit cap sensitivity moved to its own slide so a long debt table never overlaps it.
- The memo and deck follow your hold period: the pro forma shows years 1 to the hold (up to 10), and the hold and year-1 breakeven occupancy are printed with their cells.

### Tax bills, insurance quotes and loan quotes (Dec 15, 2026)
- `--tax-bill`, `--insurance-quote`, `--loan-quote` read a text PDF of each (rules only, line-start labels) onto a new "Quotes and Bills" tab: every value with its page and line, the input it belongs in (Quick Underwrite taxes, millage, insurance, loan amount, rate, amortization, lender limits; Pro Forma interest-only years, spread, loan fee), a live link to that input and a "Matches?" check. Nothing is typed into your model.
- Floating-rate lines are never read as a fixed rate (an info flag says why); a spread in bps and a term in months are converted with the math shown; two different values for one item are left blank with a warning. The tax bill and insurance premium are compared with the T-12 lines (info).
- Test files from `scripts/make_intake_samples.py` (`tests/fixtures/intake/`).
- The self-host web page takes all three too (Tax bill, Insurance quote, Loan quote fields under the offering memo). Read in memory, never stored. The hosted app doesn't show them.
- `--docs-ai` (with your own Anthropic API key, `.[ai]`) also has Claude read them, including terms only written in sentences ("a fixed rate of 6.150%... interest only for the first 24 months") and scanned ones. Same page + exact-quote check as the OM reader. Only three conversions are allowed and each is checked against the quote: months to years, bps to a decimal, % to a decimal; "24 months" coming back as 24 years fails. A floating-rate quote is never taken as a fixed rate. Rules win; Claude fills blanks only; scanned files give warnings only. Test file `narrative-loan-quote.pdf`; fake client, no network.

### Optional AI reader for offering memos (Dec 15, 2026)
- `oyu --om memo.pdf --om-ai` also has Claude read the OM with your own Anthropic API key (`pip install "own-your-underwriting[ai]"`). It finds facts the rules can't, like ones inside sentences. The PDF is sent to Anthropic's API under your account; nothing is sent without the flag.
- Every value must come with its page and the exact words printed there. Code checks both against the PDF's own text; a value that fails (quote not on that page, number not in the quote, column header not on the page) is a warning that names the page, never a number.
- The rules reader runs first and wins; Claude only fills blanks, and a disagreement is a warning. Scanned OMs give warnings only, since nothing can be checked. Refusals and cut-off answers stop with a plain message.
- Test file `tests/fixtures/om/narrative.pdf` (facts only in sentences); tests use a fake client, no network.

### IC memo and deck (Dec 15, 2026)
- `oyu-report model.xlsx` (and a new section on the web page) turns a finished workbook into an investment committee memo (Word and Markdown) and a 9-slide PowerPoint deck: deal at a glance, rent roll and unit mix, in-place operations, 5-year pro forma with an NOI chart, debt and returns (base and downside, exit cap sensitivity), items to review from the Flags tab, a page for the thesis, business plan and market, and a slide listing the cell behind every number.
- Every number is a value saved in the workbook, found by its row label and printed with its cell. Blank cells print as a dash. No market data is added; the thesis and market sections are left for the deal team.
- A workbook saved without results (by a program that doesn't calculate) is refused with a plain message, so the memo never shows dashes where there are numbers. The command line recalculates it in LibreOffice when that's installed.
- New dependencies: python-docx and python-pptx (both MIT).

### Fill your own template (Dec 11, 2026)
- `oyu ... --fill my-model.xlsx --fill-map map.csv`, or "Fill your own model" on the web page: our numbers go into a copy of your own underwriting template, in the cells your map names (or cells you've named `oyu_<key>`). Only those cells change; charts, macros, validation and every other part of the file are copied unchanged. Formula cells are skipped unless you say otherwise; blank keys stay blank. See docs/TEMPLATES.md.

### Scrub tool (Dec 11, 2026)
- `oyu-scrub`, and "Scrub a file before you share it" on the self-host web page: takes tenant names, emails, phones, IDs, notes, the property name and file properties out of a rent roll or T-12 (.xlsx or .csv) and leaves every number as it was. It re-reads the scrubbed copy and checks every computed number against the original; any change fails loudly. Not offered on the hosted version, on purpose. See docs/SCRUB.md.

### Windows app (Dec 11, 2026)
- A Windows installer: double-click, no Python, no admin rights. The Start menu shortcut opens the web app in your browser, running on your computer only (127.0.0.1), files never saved. Drop a rent roll and T-12 on the icon to get the workbook without the browser. Built and tested on a clean Windows machine in CI: install, run the sample deal, uninstall. Not code-signed yet, so Windows shows a SmartScreen warning. See docs/WINDOWS.md.
- `oyu-app` starts the same thing on any computer with Python.

### Review screen: fix a unit's status (Dec 11, 2026)
- The review screen lists rent roll units it wasn't sure about (tick "Show all units" for every one). Set a unit to occupied, vacant, non-revenue or the like, press Recheck, and occupancy, rents and the reconciliation update. Each change is listed on the Flags tab with the status the file printed.

### Short operating statements (Dec 11, 2026)
- Statements with 3 to 11 months (year-to-date, a property with a short history) are now read instead of refused, and labeled for what they are: "NOI (T-6)" for the six months, "NOI (T-6 annualized)" for six months x 12/6. Nothing is called a T-12 unless it has 12 months. A warning says it isn't a full year and that seasonal lines (utilities, snow, turnover, taxes and insurance paid in lumps) can make the annualized figure wrong.
- The Operating Statement adds an annualized column; the Quick Underwrite and the reconciliation's yearly GPR check use it. Model Link leaves every `t12_*` key blank on a short statement and adds `statement_months` and `annualized_*` keys at the end. 1-2 month statements are still refused, with a plain message.
- Month columns that skip a month (Jan, Feb, Apr) get a warning, on any statement.

### Expert panel audit fixes (Dec 11, 2026)
- Lines printed under the T-12's NOI row (capex, loan payments, owner items) stay below NOI even with no section header. "Net Cash Flow" is read as a subtotal. Before, with no printed NOI to tie to, they could land in operating expenses with no error.
- Actual vs budget T-12s ("Jan 2026 Actual | Jan 2026 Budget | Var"): the actual columns are read, budget and variance columns left out, with a note.
- Rent rolls that number units per building (Bldg 1 #101 and Bldg 2 #101) keep every unit, named building-unit. Before, the second building's units were dropped as duplicates (with errors).
- CSVs saved by Excel on Windows keep their text ("Studio – A" no longer turns into "Studio � A").
- `oyu rent-roll.xlsx t12.xlsx` works without flags, and errors print one plain line instead of a Python traceback.
- Rent roll: leased %, exposure, units on notice (re-leased or not), pre-leased vacants, units in eviction (a warning), month-to-month vs holdover leases, market and in-place rent per sq ft, leases signed in the last 90 days vs market and vs the rest of the rent roll, and balances owed when the file has a balance column. Each only when the file shows what it needs; leased % and exposure are skipped (with a note) when the statuses don't say who's on notice.
- Unit Mix adds market and in-place rent per sq ft and loss-to-lease % by floorplan.
- Operating Statement: a Net rental income subtotal, and income lines as % of GPR for the T-12 and T-3 (so rising concessions or bad debt show up).
- Reconciliation: a new check of the T-12's last-month net rental income vs the rent roll's in-place rent (5% tolerance), and a CLOSE result for checks that pass but use more than 80% of their tolerance. The Larkspur Flats sample now shows 1 warning on purpose: its last T-12 month runs 5.6% above what the leases pay.
- Quick Underwrite tab: type a price, loan, rate and amortization (and optionally a management fee %, year-1 taxes, insurance and reserves per unit) and get cap rate, price per unit and sq ft, LTV, debt yield, debt service, DSCR and cash flow after debt service, on T-12 and on T-3 income with T-12 expenses. Every input starts blank; nothing is assumed.
- Sources tab lists each input file with its SHA-256 fingerprint, so a workbook can be tied to the exact files it came from. The files are still not kept.
- Review screen shows the checks that passed (tie-outs, cross-checks) next to the flags, plus leased %, exposure and T-3 NOI on top.
- Model Link: 13 new keys added at the end (net rental income, leased %, exposure, notices, MTM, holdover, rent per sq ft, recent leases, balances owed). Existing rows didn't move.

### PDFs
- Text-based PDF rent rolls and T-12s go through the same pipeline as Excel and CSV (`oyu/pdf.py`, using pdfminer.six). Columns are laid out from where the text sits on the page; repeated page titles, headers and "Page N of M" footers are dropped; every number points to its page, line and column. No OCR, no AI.
- Flags instead of guesses: numbers run together, a value that lines up with no column, overprinted text, pages with no text. Scanned or password-protected PDFs are refused with a plain message.
- Larkspur Flats and Juniper Court printed as PDFs for tests (`scripts/make_pdf_samples.py`, `tests/fixtures/pdf/`). They give the same numbers as the Excel and CSV versions.

### One clean workbook
- Summary, Unit Mix, Rent Roll (clean), Lease Expirations, Operating Statement, T-12 (mapped), Reconciliation, Flags, Sources and Model Link tabs.
- A live Excel model, not pasted values: totals, subtotals, averages, occupancy, NOI, T-3 annualized, per-unit numbers, lease expirations, reconciliation checks and tie-outs are formulas pointing at the cleaned rent roll and mapped T-12 tabs. Re-categorize a line, fix a rent or change the as-of date and everything updates. Each formula also stores its result, so phone previews show numbers. Tested by recalculating the file in LibreOffice and matching every formula to the expected number.
- Header with the property name (read from the files' title rows, never guessed; blank to type in if not printed), rent roll as-of date and T-12 period. A different property name on the rent roll and the T-12 is a warning.
- Operating Statement: the T-12 by month on the standard chart of accounts, with T-12, T-3 annualized, per unit, % of income and the tie-out to the file's printed totals. Replaces "T-12 by Category".
- Model Link tab: key numbers in fixed rows with Excel names (`oyu_t12_noi` ...) for linking your own model. See docs/TEMPLATES.md.
- Text from a file that starts with "=" is written as text, never run as an Excel formula.
- Every summary number points to the cells it came from.
- Tie-outs to the file's own totals (rent roll total row; T-12 income, expenses and NOI). A mismatch is an error.
- Rent roll vs T-12 reconciliation: GPR vs market rent, vacancy loss vs vacant units, non-revenue units. Gaps are warnings, never auto-fixed.
- T-3 annualized next to T-12. Capex, reserves and debt service stay below NOI.

### Review and re-map
- Web app review screen: see every flag and every T-12 line it wasn't sure about, pick a category, press Recheck, then download.
- Mapping files (`type,match,category`): save your choices and reuse them (`--mapping`, `--export-mapping`, "Download my mapping file").

### Run it your way
- `oyu` command line, self-hosted web app (`uvicorn oyu.web:app`) or Docker (the README command keeps it reachable only from your own computer).
- Files are processed in memory and never stored.
- Hosted version code (accounts, email log-in links, plan limits, saved team mappings, Stripe in test mode only). Not deployed yet: see [docs/HOSTED.md](docs/HOSTED.md).

### Accuracy in the open
- `scripts/coverage.py` scores the parser on 10 synthetic files shaped like Yardi, RealPage, Entrata, AppFolio and ResMan exports. First run: 114 of 145 T-12 lines mapped clean, 23 of 35 rent roll numbers right. Now: 145 of 145 and 35 of 35, with no silent errors. Zero real property files tested so far. Details: [docs/ACCURACY.md](docs/ACCURACY.md).
- 104 tests, run on Python 3.11, 3.12 and 3.13 on every change.

### Not yet
- Scanned PDFs, offering memos, debt and returns models, multi-property files. See [docs/ROADMAP.md](docs/ROADMAP.md).
