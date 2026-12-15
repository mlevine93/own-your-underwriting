# Own Your Underwriting: project guide for Claude Code

Open-source rent roll + T-12 standardization for multifamily underwriting. Owner: Mack Levine (builds with AI, doesn't hand-code; explain changes in plain English).

## Non-negotiable rules

1. **Never invent a number.** Every output number must trace to a source cell (`Cell.ref`) or a stated computation on the Sources tab.
2. **Flag, never guess.** When a header, status, or line item can't be read with confidence, add a `Flag` and keep going. Don't silently drop or reclassify.
3. **Tie out.** Compare against the file's own totals (rent roll total row; T-12 Total Income / Total Operating Expenses / NOI). A mismatch is an `error` flag.
4. **Below NOI stays below NOI:** capex, reserves, debt service, depreciation, non-operating items.
5. **No real deal data in this repo.** Only synthetic samples from `scripts/make_samples.py`. Real files go in `private/` (git-ignored). Never use any past employer's files, templates, models, or data, and never name the employer.
6. **Uploads are never stored** by the web app or the hosted app. Keep processing in memory. Hosted stats are counts only; log errors by type, never by message. One opt-in exception, self-host only: with a workspace folder set, saved deals keep the finished workbook the user chose to save (never the uploads) in that folder (`oyu/deals.py`, docs/WORKSPACE.md). Off by default; never on the hosted app without Mack's go.
7. **Every change to parsing or mapping gets a test.** Expected values come from the sample data, not from running the parser.
8. **Stripe stays in test mode** until Mack approves Gate 4. Don't deploy, create paid resources or point the domain without his go.

## Layout

- `DESIGN.md` the look ("Own Your" style: teal `#006778`, gold `#d7a22a`, black `#101820`): tokens, type, components, do/don't. Any UI change follows it; colors change there first, then in `site/styles.css`, `site/try/try.css` and `oyu/theme.py` (`APP_CSS`, shared by `web.py` and the hosted app)
- `oyu/readers.py` Excel/CSV/PDF into a grid of `Cell(value, ref)`
- `oyu/pdf.py` text-based PDF reader (pdfminer.six, positions only, no OCR/AI); `PdfGrid.notes` become flags in `pipeline.process()`
- `oyu/rentroll.py` rent roll parsing, unit mix, loss-to-lease, expirations
- `oyu/coa.py` chart of accounts, keyword rules, and `Mapping` / `load_mapping()` for user mapping CSVs (`type,match,category`)
- `oyu/t12.py` T-12 parsing, sections, subtotals, tie-outs, T-3 annualized
- `oyu/reconcile.py` rent roll vs T-12 checks; gaps are warnings, never auto-fixes
- `oyu/thresholds.py` every warning threshold (reconciliation tolerances, T-3 swing, rent/market, lease dates, bad debt, agency floors), each `source` (cited lender rule) or `default` (ours, labeled). Read with `current()[key]`; `process(thresholds=...)`, CLI `--thresholds` / `--export-thresholds`, web `/api/thresholds`. Listed on the Sources tab. Never add an unlabeled threshold or an uncited "source". See docs/THRESHOLDS.md; tested in `tests/test_thresholds.py`
- `oyu/pipeline.py` `process()`; `to_workbook()` is re-exported from `oyu/workbook.py`, the live Excel model (formulas back to the two data tabs, each with a stored result; Model Link tab). `oyu/header.py` reads the property name from title rows
- `tests/test_workbook.py` recalculates the workbook in LibreOffice (`soffice`) and checks every formula matches; CI installs LibreOffice on 3.12 and sets `OYU_REQUIRE_LIBREOFFICE=1`
- `oyu/cli.py` `oyu` command (`--mapping`, `--export-mapping`); `oyu/web.py` FastAPI app: `/` page with a review step, `/api/review` (JSON), `/process` (xlsx), `/api/mapping` (CSV). Stateless: the browser re-sends files each step
- `oyu/hosted/` the hosted version (v0.3): `app.py` (FastAPI: sign-up, email log-in links, limits, account page), `db.py` (all storage; never files, names or dollars), `billing.py` (Stripe, test mode only), `config.py` (env settings, plan limits, refuses live Stripe keys), `admin.py` (`oyu-admin`). See docs/HOSTED.md
- `scripts/make_samples.py` builds `samples/` and `samples/expected.json`
- `scripts/make_pms_samples.py` builds `tests/fixtures/pms/`: synthetic files shaped like Yardi, RealPage, Entrata, AppFolio and ResMan exports (approximations, not copies), plus their `expected.json`
- `scripts/make_edge_samples.py` builds `tests/fixtures/edge/`: the Juniper Court rent roll in three shapes that used to fool the parser (cover sheet, subtotal rows with a recap block, future residents and MTM leases), plus `expected.json`; tested in `tests/test_edge_shapes.py`
- `scripts/make_subsidy_samples.py` builds `tests/fixtures/subsidy/`: the Alder Commons rent roll with Section 8 / LIHTC / HAP units, written as a subsidy column, status words, and HAP charge rows, plus `expected.json`; tested in `tests/test_subsidy.py`
- `scripts/make_pdf_samples.py` builds `tests/fixtures/pdf/` (needs reportlab, in `.[dev]`): Larkspur Flats and Juniper Court printed as PDF reports, plus an image-only "scan"; answers are the existing expected.json files; tested in `tests/test_pdf.py`
- `scripts/coverage.py` scores the parser on those files (percent of T-12 lines mapped clean, rent roll numbers right)
- `oyu/fill.py` fill the user's own template (`--fill`, web `/api/fill`): zip-level edit of mapped cells only, keys from the Model Link tab; tested in `tests/test_fill.py`
- `oyu/t12.py` also reads 3-11 month statements: `T12.period` ("T-6"), `T12.annual` ("T-6 annualized"), `T12.factor` (12/n). Metric names use these, so never hard-code "(T-12)" for a statement's own numbers; `t12_*` Model Link keys stay blank on short statements. Tested in `tests/test_partial_t12.py`
- `tests/test_concessions.py` concession column / codes, effective rent, other charges (`rentroll.CONC` metric names, `Unit.concession`, `is_concession_code`)
- `tests/test_bed_mix.py` bedroom mix (`rentroll.bed_bath`, `RentRoll.bed_mix`, Unit Mix "By bedrooms" table); unknown counts are "Not shown", never guessed
- `tests/test_rollover.py` expirations in dollars (`rentroll.EXP` metric names, `Rent` on each `RentRoll.expirations` row, month-to-month vs holdover split)
- `oyu/browser.py` + `oyu/review.py` the in-browser "try it" page (`site/try/`, Pyodide): `review.py` holds the review-screen JSON shared by `web.py`, the hosted app and the browser, with no web framework. `site/scripts/build-try.mjs` bundles every `oyu/*.py` except `web.py`/`desktop.py`, so keep new parser modules free of FastAPI. Tested in `tests/test_browser.py` and `site/tests/try.test.js` (CI job `site`)
- `oyu/scrub.py` `oyu-scrub` and web `/api/scrub` (self-host only; `render_page(scrub=False)` on hosted): header-word rules for personal columns, stand-ins, regex for emails/phones/SSNs, property name, file metadata; re-reads and compares every metric. Tested in `tests/test_scrub.py`
- `oyu/desktop.py` the double-click app (`oyu-app`): web app on 127.0.0.1 + browser; file paths go to the CLI. `packaging/windows/` builds it (PyInstaller `build.py`, Inno Setup `installer.iss`, `smoke_test.py`); `.github/workflows/windows.yml` builds, installs, smoke-tests and uninstalls on Windows. See docs/WINDOWS.md
- `tests/test_trade_outs.py` new vs renewal + trade-outs (`rentroll.trade_name`, `Unit.prior_rent` / `move_in` / `lease_kind`, `RENEWAL_GAP_DAYS`)
- `tests/test_lease_dates.py` lease date checks (`rentroll._lease_date_checks`, `Unit.date_issue`, thresholds `rr_max_lease_months`, `rr_oldest_lease_year`); warnings only, never a changed date
- `tests/test_pro_forma.py` the "Pro Forma" tab (`workbook._pro_forma_tab`, inputs `PF_INPUTS`; links to Quick Underwrite rows 6-9, 17, 22, 24, 33, so move those rows only with this tab); IRR recalculated in LibreOffice. Renovation block rows 39-48 (`workbook._rehab_block`, `RH_INPUTS`) feeds rows 14 and 18; exit cap sensitivity rows 50-58 (`workbook._exit_cap_sensitivity`, step in B51); downside case rows 60-80 (`workbook._downside_case`, `DN_INPUTS`)
- `tests/test_operating_build.py` the "Operating Build" tab (`workbook._operating_build_tab`, rows `OB_*`): revenue from GPR down (loss % of GPR, blank = T-12 share carried forward) and each expense line with its own growth, years 1-6 in columns C-H; feeds Pro Forma rows 14 (income) and 15 (expenses). Tax reassessment on Quick Underwrite rows 14-15 (ratio x millage x price, shown in C15; row 11 wins). Blank inputs = the T-12 grown at Pro Forma B6/B7
- `tests/test_sources_uses.py` sources and uses on Pro Forma rows 83-103 (`workbook._sources_uses`, `SU`, `SU_INPUTS`): loan fees, financing costs, capex and reserves at closing; equity (B100) is the levered year-0 flow (B31); Deal Summary shows Total uses / Equity required / Equity % of total uses
- `tests/test_other_income.py` other income by type (`coa.OTHER_INCOME_TYPES`, `other_income_type`): "Other income type" column at the end of T-12 (mapped) (editable), "Other income by type" table at the bottom of the Operating Statement with utility recovery (RUBS / utilities). The category stays `other_income`
- `tests/test_debt_schedule.py` debt schedule on Pro Forma rows 106-128 (`workbook._debt_schedule`, `DB`, `DB_INPUTS`): IO years then amortizing on the remaining term, floating rate (index by year, cap strike, spread), refinance at end of year 1-4; feeds Pro Forma row 20, payoff G26, refi proceeds into rows 31 and the downside; Quick Underwrite B33 = year-1 debt service
- `tests/test_breakeven.py` breakeven occupancy on Pro Forma rows 131-137 (`workbook._breakeven`, `BE`): (opex + debt service) / (GPR + other income), years 1-5; Deal Summary "Breakeven occupancy, year 1"
- `tests/test_hold_period.py` hold period: Pro Forma B12 (blank = 5, used value in C12 = `HOLD`), 10 cash-flow years C-L plus year 11 exit NOI in M (`PF_YEARS`, `PF_TEN`, `MAX_HOLD`); sale in B24-B27 (not G); flows after the sale are 0; refinance must be before the sale year; sensitivity IRR/multiple in M/N. Deal Summary "Hold period (years)", "Sale price at exit"; oyu/report.py reads those labels
- `tests/test_waterfall.py` GP/LP waterfall on Pro Forma rows 140-175 (`workbook._waterfall`, `WF`, `WF_ROWS`, `WF_OUT`): LP share, pref, promote, optional second LP-IRR hurdle; yearly compounding on row 31; Deal Summary "GP / LP waterfall" section (LP IRR, LP equity multiple, GP IRR, GP promote earned)
- `tests/test_price_cap_grid.py` two-way sensitivity on Pro Forma rows 178-221 (`workbook._price_cap_grid`, `GR`, `GR_IRR`, `GR_EM`, `GR_FLOW`): price step and exit cap step typed in B179/B180 (blank = no grid); levered IRR and equity multiple, 5 prices x 5 caps; one row of cash flows per cell (price change = equity change at year 0, loan/closing costs/taxes as typed; sale re-priced at that cap); middle cell = B33
- `tests/test_reno_premium.py` proven renovation premium: `rentroll._read_finish` (exact finish headers like "Renovated" / "Finish"; else a whole word in the floorplan name; codes like "A1R" never guessed; unreadable values = info flag), "Finish (Renovated / Classic)" column on Rent Roll (clean) (editable), "Renovation premium proven on the rent roll" table on Unit Mix (occupied units, by bedrooms, weighted by renovated units, `ctx.reno_cell`), reference in Pro Forma C42 (never fills B42), Deal Summary "Value-add" section (last, so no rows above it move)
- `tests/test_deal_summary.py` the "Deal Summary" tab (`workbook._deal_summary_tab`, target cap in B6): links to Quick Underwrite rows 6-7, 23, 28-34, 46-47 and Pro Forma B8, C12, B24, B32-B35, B76-B78, so move those cells only with this tab
- `tests/test_debt_sizing.py` debt sizing on Quick Underwrite rows 39-48 (`workbook._debt_sizing_block`, inputs `DS_INPUTS`): max loan by LTV / DSCR / debt yield, binding limit; recalculated in LibreOffice
- `tests/test_review_units.py` unit status fixes from the review screen (`unit_status` in `pipeline.process`)
- `tests/test_audit_dec15.py` Dec 15 outside-audit fixes: CSV from the browser (memoryview), plain error for a damaged .xlsx, levered returns blank without a rate or with no equity (Pro Forma B29 says why), red error note in row 4 of every summary tab
- `tests/test_panel_audit.py` the Dec 11 expert panel audit fixes (hand-worked numbers; Quick Underwrite recalculated in LibreOffice)
- `oyu/report.py` + `oyu/deck.py` IC memo (Markdown, Word) and deck (PowerPoint) from a finished, saved workbook (`oyu-report`, web `/api/report`): figures found by row label on Deal Summary / Summary / Quick Underwrite / Pro Forma / Unit Mix / Operating Statement, each printed with its cell; blank = dash; no market data; thesis/market are placeholders. Refuses a workbook with no saved results (CLI recalcs in LibreOffice if installed; web never writes to disk). Deck follows DESIGN.md, no shape styles (no shadows). If you rename a Deal Summary label, update `report.deal_figs`. The pro forma table and deck slide show years 1 to the hold (Deal Summary "Hold period (years)"). Tested in `tests/test_report.py`
- `oyu/deals.py` saved deals and pipeline (opt-in workspace: `OYU_WORKSPACE`, `oyu-app --workspace`, `oyu-deals`): `deals.json` + `deals/<id>/v<n>.xlsx` in the user's folder; numbers from `report.deal_figs` with their cells; web `/deals`, `/api/deals*` (404 when off; changes need the `X-OYU-Deals` header); private-mode page unchanged. See docs/WORKSPACE.md; tested in `tests/test_deals.py`
- `oyu/om.py` rules-only offering memo reader (`--om`, web form field `om`, `process(om=...)` -> `Report.om`): facts only from lines that START with a known label, broker financial lines matched by column to the header above them, refs like "om.pdf p2 L7"; two different values for one fact = blank + warning; a broker column that doesn't foot = warning; gaps vs your files are warnings (`compare_flags`). Never changes our numbers or fills inputs. `oyu/om_tab.py` writes the "Broker vs Actual" tab. Fixtures from `scripts/make_om_samples.py` (`tests/fixtures/om/`); tested in `tests/test_om.py`
- `oyu/om_ai.py` optional AI reader (`--om-ai`, `process(om_ai=True, ai_client=...)`, extra `.[ai]`, self-host CLI only): one Claude request with the PDF and a JSON schema; every value must give page + exact quote, and `check()` verifies the quote is on that page's text layer and the number is in the quote, else a warning (never a value). Rules reader wins; AI fills blanks only. Never call the real API in tests: use the fake client in `tests/test_om_ai.py`. Why: AI can misread or invent numbers, and the never-invent rule still applies
- `tests/test_core.py` (Larkspur Flats sample), `tests/test_pms_formats.py` (export shapes; known gaps are `xfail(strict=True)`, so remove the mark when a fix lands)

## Commands

- `pip install -e ".[dev]"` then `pytest`
- `python scripts/make_samples.py` / `python scripts/make_pms_samples.py` after changing sample data
- `python scripts/coverage.py` to see how the parser does on the messy export shapes
- `uvicorn oyu.web:app --reload` (self-host) / `OYU_SIGNUPS_OPEN=1 uvicorn oyu.hosted.app:app --reload` (hosted, needs `.[hosted]`)

## License

AGPL-3.0-only for the core. Commercial license terms are in COMMERCIAL.md (draft; needs a lawyer before launch).
