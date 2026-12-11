# Accuracy scorecard

How well the parser reads messy files, with the misses left in. The landing page's "Accuracy, in the open" section is built from this file. Update both together.

## How it's measured

`python scripts/coverage.py` runs the parser on the files in `tests/fixtures/pms/` and compares each result to `tests/fixtures/pms/expected.json`. The expected numbers come straight from the data in `scripts/make_pms_samples.py`, never from running the parser.

The ten files are one made-up 24-unit property, saved in five shapes that look like Yardi, RealPage, Entrata, AppFolio and ResMan exports (a rent roll and a T-12 each). The shapes are approximations from general knowledge, not copies of real exports.

## Synthetic files

| Measure | First run (commit a2377ea, Dec 3, 2026) | Today (main, Dec 4, 2026) |
|---|---|---|
| Files parsed without crashing | 10 of 10 | 10 of 10 |
| T-12 lines mapped to the right category, no flag | 114 of 145 (78.6%) | 145 of 145 (100%) |
| T-12s with income, opex and NOI all right | 3 of 5 | 5 of 5 |
| Rent roll headline numbers right | 23 of 35 (65.7%) | 35 of 35 |
| Rent rolls fully right | 2 of 5 | 5 of 5 |
| Wrong numbers with no flag (silent errors) | 2 rent rolls | 0 on these 10 files |

What failed on the first run:

- AppFolio-style rent roll: "Notice-Unrented" was counted as vacant, and the property heading row was counted as a unit. Silent.
- ResMan-style rent roll: a merged "Rent" header over Market and Lease columns made market rent show up as in-place rent. Silent.
- Yardi-style rent roll: two-row header, one row per charge, a repeated future-resident section. Flagged.
- Entrata-style T-12 with no section headers: two lines were ambiguous and left out. Flagged.
- AppFolio-style T-12 with 24 months plus a Total column: every line got a false "doesn't add up" error.
- ResMan-style T-12 with losses printed as positive numbers under "Less:": income overstated, caught by the tie-out.

A score on these 10 files only covers these 10 files. Each time new files turn up a wrong number with no flag, it gets listed here with its fix.

Found later, in a Dec 8, 2026 audit with new synthetic files (all fixed, tests in `tests/test_silent_errors.py`):

- T-12 with the newest month printed first: T-3 annualized used the oldest 3 months. Silent.
- Rent roll statuses "Not Occupied", "Non-Occupied" and "Pre-Leased" were counted as occupied. Silent apart from "rent is blank" warnings.
- "Reserved Parking" income was moved below NOI because of the word "reserve". Caught only when the file prints a Total Income row.
- The "as of" date printed on the rent roll was ignored; lease expirations used today unless a date was entered. Silent.
- Wrong category with NOI unchanged: "Property Management Salaries" as management fee, "Sales Tax" / "Franchise Tax" as real estate taxes, "Water Heater Replacement" and "Vehicle Gas" as utilities, "Security Deposit Interest" as contract services, "Common Area Cleaning" as turnover. Silent, since NOI still tied.
- T-3 annualized multiplied lines paid in lumps (insurance or taxes in one month) by 4. Now flagged per line.

The catch: the same person (with Claude) built these test files and wrote the fixes. 100% proves the fixes work on these versions of the shapes, not on real exports.

## Real files

| Measure | Result |
|---|---|
| Real rent rolls and T-12s tested | 0 so far |

Beta files will be scored the same way and the results added here, good or bad. Real files are never committed: each problem a real file shows gets a synthetic test file in the same shape.

## Not tested against anyone else

We haven't run any other tool on these files, so we make no claim to be more accurate than any of them.
