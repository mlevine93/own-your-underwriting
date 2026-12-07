# Changelog

## 0.3.0 (unreleased): first public release

The first tagged release. Earlier versions (0.1.0 and 0.2.0) were private and never tagged; what they added is folded in here.

### Read messy exports
- Rent rolls and T-12s from Excel or CSV, in common property-management export shapes: title rows, two-row and merged headers, one row per lease charge, floorplan subtotals, future-resident sections, compound statuses like Notice-Unrented, 13 or 24 month columns, losses printed as positives under "Less:", and T-12s with no section headers.
- Anything it can't read with confidence goes on the Flags tab instead of being guessed.
- Skips a cover or notes sheet and reads the first sheet that holds a table. Subtotal rows named after the floorplan ("Oak Subtotal") aren't counted as units. Future and applicant rows listed under an occupied unit aren't counted twice. An "MTM" lease end counts as month-to-month instead of "no lease end date".
- Seven more synthetic rent rolls with answers written from a spec (`tests/fixtures/openrentroll/`), brought over from the OpenRentRoll prototype.

### One clean workbook
- Summary, Unit Mix, Rent Roll (clean), Lease Expirations, T-12 by Category, T-12 (mapped), Reconciliation, Flags and Sources tabs.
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
- PDFs and scanned statements, offering memos, debt and returns models, multi-property files. See [docs/ROADMAP.md](docs/ROADMAP.md).
