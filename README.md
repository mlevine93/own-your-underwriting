# Own Your Underwriting

**Drop in a rent roll and a T-12. Get back clean, standardized multifamily underwriting, with every number traced to the cell it came from.**

<!-- TODO before launch: a 10-second GIF here showing upload -> workbook. -->

Free and open source. Run it yourself, or use the hosted version (coming soon).

## What it does

Give it a rent roll and a T-12 (Excel or CSV). It handles common export shapes: title rows, two-row and merged headers, one row per lease charge, floorplan subtotals, status codes like Notice-Unrented, 13 or 24 month columns, losses printed as positives, and statements with no section headers. Real exports vary; anything it can't read with confidence is flagged. It gives you back one workbook:

| Tab | What's in it |
| --- | --- |
| Summary | Units, occupancy, market vs in-place rent, loss-to-lease, income, expenses, NOI (T-12 and T-3 annualized), per-unit numbers |
| Unit Mix | Units, occupancy, size and rents by floorplan |
| Rent Roll (clean) | Every unit in one standard layout, with its source row (and each lease charge, for charge-row rent rolls) |
| Lease Expirations | Occupied leases expiring by month, plus month-to-month |
| T-12 by Category | The T-12 rolled up to one standard chart of accounts |
| T-12 (mapped) | Every line item, the category it went to, and why |
| Reconciliation | Rent roll vs T-12: GPR vs market rent, vacancy loss vs vacant units, non-revenue units |
| Flags | Everything a human should look at before trusting the numbers |
| Sources | How every summary number was computed and from which cells |

## The accuracy rules

1. **Every number traces to its source.** Nothing in the output exists without a cell reference behind it.
2. **Flag, never guess.** A line item it can't map, a status it doesn't recognize, or a total that doesn't add up goes on the Flags tab.
3. **Tie out to the file's own totals.** If the T-12 says NOI is X, the tool checks its mapped lines sum to X and tells you when they don't.
4. **Capex, reserves and debt service stay below NOI.** Always.
5. **Your files aren't stored.** Uploads are processed in memory and thrown away.

## Run it

```bash
pip install -e .
oyu --rent-roll rent-roll.xlsx --t12 t12.xlsx --as-of 2026-11-30 --out underwriting.xlsx
```

Or the web app:

```bash
pip install -e .
uvicorn oyu.web:app --reload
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

## Review and re-map

In the web app, press **Review** instead of downloading straight away. You'll see every flag and every T-12 line the tool wasn't sure about, each with a category picker. Press **Recheck** to see the new tie-outs, then download the workbook. **Download my mapping file** saves your choices so the next upload maps those lines the same way.

## Use your own chart of accounts

```bash
oyu --export-mapping my-mapping.csv     # the built-in rules, as a CSV you can edit in Excel
oyu --t12 t12.xlsx --mapping my-mapping.csv --out underwriting.xlsx
```

A mapping file has three columns: `type,match,category`. `line` rows map one line item by name, `account` rows map an account code, and `keyword` / `below_line` rows are matching rules checked top to bottom. If your file has keyword rows, they replace the built-in ones. The built-in rules live in [`oyu/coa.py`](oyu/coa.py).

## What's not in v1

PDFs and scanned statements, offering memos, AI extraction, debt and returns models, multi-property files. See [docs/ROADMAP.md](docs/ROADMAP.md).

## Tests

```bash
pip install -e ".[dev]"
pytest
```

The expected numbers in the tests are computed straight from the sample data in `scripts/make_samples.py` and `scripts/make_pms_samples.py`, never from the parser itself. `python scripts/coverage.py` scores the parser on the synthetic export shapes.

## License

[AGPLv3](LICENSE). Use it, change it and self-host it for free. If you offer a modified version to others over a network, you must publish your changes. A commercial license is available for teams that want to embed it or keep changes private: see [COMMERCIAL.md](COMMERCIAL.md).

Contributions: see [CONTRIBUTING.md](CONTRIBUTING.md). Outside pull requests will need a signed [Contributor License Agreement](CLA.md) (draft, not in effect yet).

## Who built it

Built by [Mack Levine](https://mackloganlevine.com), who spent about a decade in institutional multifamily (acquisitions, JVs, preferred equity, asset management and dispositions). He builds with AI and doesn't hand-code.

Want it set up for your team or wired into your own model? [Get in touch](https://mackloganlevine.com/#hi).
