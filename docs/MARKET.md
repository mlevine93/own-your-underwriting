# Market data

The Market tab puts public market data for the property's area next to your model, with the source, geography and
data year beside every number. It can also show your own market export (the file your market-data subscription lets
you download), as printed.

Nothing on the Market tab feeds the model, and nothing on it is a forecast. Rent growth comes from your market file or
from your own assumption (Pro Forma B6), never from us.

## What it pulls (free public data)

| Section | Source | Geography | Key |
|---|---|---|---|
| Population, households, median income, renters, median gross rent, rental vacancy, change over 5 years | Census American Community Survey, 5-year estimates | County and census tract | Free Census key (required) |
| Unemployment rate, employed residents, labor force (latest month and a year earlier) | BLS Local Area Unemployment Statistics | County | None (25 requests a day). A free BLS key raises it to 500 |
| Homes permitted, all sizes and 5+ unit buildings, last 5 years | Census Building Permits Survey, county annual files | County | None |
| Fair Market Rents, studio to 4 bedrooms | HUD Fair Market Rents | HUD's FMR area (metro or county), or the ZIP code where HUD sets Small Area FMRs | Free HUD token (required) |
| 5- and 10-year Treasury yields | FRED (Federal Reserve H.15 data) | United States | Free FRED key (required) |

Computed rows (renter share, rental vacancy rate, change over time, permits per 1,000 households, your rate over the
10-year Treasury) are live formulas on the tab, each saying what it divides by what.

What free data can't give you: rent comps, a property-level supply pipeline, market rent growth forecasts. Firms that
need those already pay for them, so bring the export (below).

## What leaves your machine

Only when you ask for market data:

- `--market-address`: the address goes to the U.S. Census geocoder, which returns the county and tract. The county and
  tract codes (not the address) then go to Census, BLS, HUD and FRED.
- `--market-county 06075`: only the county code goes out. No address.

Your rent roll, T-12 and other files never leave. Keys are never written to the workbook, a log or the cache.
Responses are saved on your machine for 30 days (`~/.cache/oyu/market`, or `OYU_MARKET_CACHE`) so the same deal
doesn't ask again; `--market-no-cache` turns that off and `--market-offline` uses only the saved copies.

## Getting the free keys (about 5 minutes)

1. Census: go to https://www.census.gov/data/developers/api-key.html, click "Request a KEY", fill in your name and email, click the link in the
   email to activate it. Then set `OYU_CENSUS_KEY` to the key.
2. HUD: go to https://www.huduser.gov/portal/dataset/fmr-api.html, follow the link to create an account, then create a token. Set
   `OYU_HUD_TOKEN` to it.
3. FRED: sign in at https://fredaccount.stlouisfed.org, open "API Keys", request a key. Set `OYU_FRED_KEY` to it.
4. Optional, BLS: https://data.bls.gov/registrationEngine/ . Set `OYU_BLS_KEY`.

On Windows (PowerShell): `setx OYU_CENSUS_KEY "your-key"`, then open a new window. On Mac/Linux: add
`export OYU_CENSUS_KEY=your-key` to your shell profile.

A key you haven't set doesn't stop anything: that source is listed under "What's missing and why" with where to get
the key, and the rest still come through.

## Your own market export

`--market-file riverbend.xlsx` reads a table with a Period column (quarter, month or year) and any of: asking rent
(per unit or per sq ft), effective rent, vacancy, occupancy, inventory, under construction, deliveries, net
absorption, concessions, asking or effective rent growth. Columns are found by their header words; a header we don't
recognize is listed in Flags, never guessed. Rows the file marks as a forecast (in the period text, a forecast column,
or under a "Forecast" heading) are labeled "Forecast (your file)". A "%" column printed as points (5.2 for 5.2%) is
divided by 100 and the Flags tab says so.

Sample files (made up): `tests/fixtures/market/riverbend-market-quarterly.csv`, `riverbend-north-annual.xlsx`.

## Your rents next to public rents

With public data pulled and a rent roll, the Market tab adds "Your rent roll vs public rent figures (context, not comps)":
your average in-place rent (occupied units) by bedroom count next to HUD's Fair Market Rent for the same count, and your
all-units average next to the Census median gross rent for the county (and tract). Each row shows the difference in
dollars and percent, as live formulas linked to the Unit Mix tab and the public figures above it. The IC memo's Market
section carries the same table.

Read it as context. Your rents are contract rents; HUD and Census figures are gross rents (rent plus tenant-paid
utilities). HUD's is the 40th percentile for recent movers across the whole FMR area; the Census median covers every
rented home of every size over five years. Nothing is adjusted. A figure that wasn't pulled (say, no HUD token) or a
bedroom count the rent roll doesn't show stays blank, with the reason in the row.

## On the web page (self-host and the desktop app)

Under "3. Market data": type the property address (or the 5-digit county code), tick "Fetch public data", and/or pick
your market export. Public data is fetched only when you download the workbook (or save it as a deal), never on Review,
and only with the box ticked. The page shows which keys this computer has (never the keys themselves). The hosted app
doesn't offer this yet.

## Commands

```
oyu rent-roll.xlsx t12.xlsx --market-address "123 Main St, City, ST 12345"
oyu rent-roll.xlsx t12.xlsx --market-county 06075 --market-file market-export.xlsx
```

The IC memo (`oyu-report`) gets a "Market" section and the deck a Market slide when the workbook has a Market tab.

## Notices the sources ask us to show

- This product uses the Census Bureau Data API but is not endorsed or certified by the Census Bureau.
- This product uses the FRED® API but is not endorsed or certified by the Federal Reserve Bank of St. Louis.
  FRED terms of use: https://fred.stlouisfed.org/docs/api/terms_of_use.html
- BLS.gov cannot vouch for the data or analyses derived from these data after the data have been retrieved from BLS.gov.

## Not yet

- The hosted app doesn't offer market data yet (it needs Mack's go: an address leaving the server is a privacy change).
- Rent comps and sale comps: not from public data.
