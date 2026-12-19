"""Build tests/fixtures/market/: made-up public-data answers and two made-up market exports.

Everything here is synthetic. The place is "Riverbend County, Example State" with FIPS 99 / 001 (state 99 doesn't
exist, so nobody can mistake these numbers for a real county). The answers are shaped like the documented responses
of the Census geocoder, the Census ACS API, the BLS v2 API, the Census county permits file, the HUD FMR API and FRED.
The two market exports are shaped like the tables paid market-data services let subscribers download (our own
column wording; no vendor's file, name or branding). Expected values are written here by hand, not read back.

    python scripts/make_market_samples.py
"""

from __future__ import annotations

import csv
import io
import json
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "market"
ADDRESS = "100 Example Way, Riverbend, EX 99001"
NAME = "Riverbend County, Example State"

ACS_HEAD = ["NAME", "B01003_001E", "B11001_001E", "B19013_001E", "B25003_001E", "B25003_003E", "B25064_001E", "B25004_002E",
            "B25004_003E", "state", "county"]
ACS_2024 = [NAME, "412000", "161000", "71250", "158000", "63200", "1385", "3100", "620", "99", "001"]
ACS_2019 = [NAME, "380000", "148000", "58400", "", "", "1090", "", "", "99", "001"]  # only the four "change" variables are read
ACS_TRACT = ["Census Tract 204.01; Riverbend County; Example State", "5200", "2300", "-666666666", "2250", "1490", "1410", "95",
             "20", "99", "001", "020401"]


def responses() -> dict[str, str]:
    geo = {"result": {"input": {"address": {"address": ADDRESS}}, "addressMatches": [{
        "matchedAddress": "100 EXAMPLE WAY, RIVERBEND, EX, 99001",
        "coordinates": {"x": -100.5, "y": 40.25},
        "addressComponents": {"zip": "99001", "city": "RIVERBEND", "state": "EX"},
        "geographies": {
            "States": [{"STATE": "99", "NAME": "Example State"}],
            "Counties": [{"STATE": "99", "COUNTY": "001", "GEOID": "99001", "NAME": "Riverbend County", "BASENAME": "Riverbend"}],
            "Census Tracts": [{"STATE": "99", "COUNTY": "001", "TRACT": "020401", "GEOID": "99001020401", "NAME": "Census Tract 204.01"}],
        }}]}}
    bls = {"status": "REQUEST_SUCCEEDED", "responseTime": 120, "message": [], "Results": {"series": [
        {"seriesID": "LAUCN990010000000003", "data": [
            {"year": "2026", "period": "M10", "periodName": "October", "value": "3.9", "footnotes": [{"code": "P", "text": "Preliminary."}]},
            {"year": "2026", "period": "M09", "periodName": "September", "value": "3.8", "footnotes": [{}]},
            {"year": "2025", "period": "M13", "periodName": "Annual", "value": "3.6", "footnotes": [{}]},
            {"year": "2025", "period": "M10", "periodName": "October", "value": "3.5", "footnotes": [{}]}]},
        {"seriesID": "LAUCN990010000000005", "data": [
            {"year": "2026", "period": "M10", "periodName": "October", "value": "208,400", "footnotes": [{"code": "P", "text": "Preliminary."}]},
            {"year": "2025", "period": "M10", "periodName": "October", "value": "204,300", "footnotes": [{}]}]},
        {"seriesID": "LAUCN990010000000006", "data": [
            {"year": "2026", "period": "M10", "periodName": "October", "value": "216,900", "footnotes": [{}]},
            {"year": "2025", "period": "M10", "periodName": "October", "value": "211,700", "footnotes": [{}]}]},
    ]}}
    fmr = {"data": {"county_name": "Riverbend County", "counties_msa": "Riverbend County", "town_name": "", "metro_status": "1",
                    "metro_name": "Riverbend, EX MSA", "area_name": "Riverbend, EX MSA", "smallarea_status": "0",
                    "basicdata": {"Efficiency": 1102, "One-Bedroom": 1214, "Two-Bedroom": 1437, "Three-Bedroom": 1880,
                                  "Four-Bedroom": 2150, "year": "2027"}, "year": "2027"}}
    fred_info = {"seriess": [{"id": "X", "notes": "For further information regarding treasury constant maturity data, please refer to the H.15 Statistical Release notes."}]}
    obs10 = {"observations": [{"date": "2026-12-15", "value": "."}, {"date": "2026-12-14", "value": "4.31"}]}
    obs5 = {"observations": [{"date": "2026-12-14", "value": "3.98"}]}
    return {
        "geocoder": json.dumps(geo),
        "acs2025": "error: unknown/unsupported geography hierarchy",  # never asked: the 2025 release answers 404
        "acs2024": json.dumps([ACS_HEAD, ACS_2024]),
        "acs2019": json.dumps([ACS_HEAD, ACS_2019]),
        "acs2024tract": json.dumps([ACS_HEAD[:-2] + ["state", "county", "tract"], ACS_TRACT]),
        "bls": json.dumps(bls),
        "fmr": json.dumps(fmr),
        "fred_series": json.dumps(fred_info),
        "fred_DGS10": json.dumps(obs10),
        "fred_DGS5": json.dumps(obs5),
    }


# Census county annual permits file: 2 header lines, a blank line, then one row per county (30 columns).
PERMITS = {2025: (410, 2380), 2024: (395, 1620), 2023: (402, 2950), 2022: (388, 3310), 2021: (420, 1840)}  # (1-unit units, 5+ units)


def permits_file(year: int) -> str:
    top = ["Survey", "FIPS", "FIPS", "Region", "Division", "County", "1-unit", "", "", "2-units", "", "", "3-4 units", "", "",
           "5+ units", "", "", "1-unit rep", "", "", "2-units rep", "", "", "3-4 units rep", "", "", "5+ units rep", "", ""]
    sub = ["Date", "State", "County", "Code", "Code", "Name"] + ["Bldgs", "Units", "Value"] * 8
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(top)
    w.writerow(sub)
    w.writerow([])
    one, five = PERMITS[year]
    for st, co, name, (u1, u5) in (("98", "003", "Other County", (90, 12)), ("99", "001", "Riverbend County", (one, five)),
                                   ("99", "003", "Lakeshore County", (55, 0))):
        row = [str(year), st, co, "3", "7", name]
        for units in (u1, 10, 12, u5):  # 2-unit and 3-4 unit groups: 10 and 12 homes every year
            row += ["1", str(units), str(units * 250000)]
        row += ["0", "0", "0"] * 4
        w.writerow(row)
    return buf.getvalue()


# A quarterly export with a forecast section marked in the period text; rent growth printed as a % string.
QUARTERS = [("2024 Q3", 1520, 1488, "7.9%", "2.1%", 41200, 2650, 610, 540),
            ("2024 Q4", 1515, 1480, "8.1%", "1.6%", 41450, 2480, 250, 120),
            ("2025 Q1", 1528, 1492, "8.0%", "1.4%", 41800, 2210, 350, 390),
            ("2025 Q2", 1546, 1510, "7.6%", "1.5%", 42100, 1980, 300, 460),
            ("2025 Q3", 1551, 1515, "7.5%", "2.0%", 42500, 1730, 400, 470),
            ("2026 Q4 Forecast", 1583, 1548, "7.1%", "2.3%", 43900, 900, 220, 300)]


def quarterly_csv() -> str:
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["Market Report Export"])
    w.writerow(["Market: Riverbend Metro - Multifamily"])
    w.writerow([])
    w.writerow(["Period", "Asking Rent Per Unit", "Effective Rent Per Unit", "Vacancy Rate", "Asking Rent Growth YoY",
                "Inventory Units", "Under Construction Units", "Net Delivered Units", "Absorption Units", "Cap Rate"])
    for p, ar, er, vac, g, inv, uc, dlv, ab in QUARTERS:
        w.writerow([p, f"${ar:,}", f"${er:,}", vac, g, f"{inv:,}", f"{uc:,}", dlv, ab, "5.6%"])
    return buf.getvalue()


# An annual export, .xlsx: a submarket column, growth and occupancy printed as points, a "Forecast" heading row.
YEARS = [(2022, 1398, 94.1, 6.8), (2023, 1421, 93.2, 1.6), (2024, 1440, 92.8, 1.3), (2025, 1468, 93.0, 1.9)]
FORECAST = [(2026, 1501, 93.4, 2.2), (2027, 1536, 93.9, 2.3)]


def annual_xlsx() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Submarket Trends"
    ws.append(["Submarket Trends (annual)"])
    ws.append([])
    ws.append(["Year", "Submarket", "Avg Effective Rent", "Occupancy %", "Effective Rent Growth %", "Notes"])
    for y, rent, occ, g in YEARS:
        ws.append([y, "Riverbend North", rent, occ, g, ""])
    ws.append(["Forecast"])
    for y, rent, occ, g in FORECAST:
        ws.append([y, "Riverbend North", rent, occ, g, ""])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def expected() -> dict:
    tot = {y: one + 10 + 12 + five for y, (one, five) in PERMITS.items()}
    return {
        "address": ADDRESS,
        "place": {"state": "99", "county": "001", "county_name": "Riverbend County", "tract": "020401", "zip": "99001"},
        "acs": {"year": 2024, "vintage": "2020-2024 (5-year estimates)", "pop": 412000, "households": 161000, "income": 71250,
                "occupied": 158000, "renters": 63200, "rent": 1385, "for_rent": 3100, "rented_vacant": 620,
                "renter_share": 63200 / 158000, "rent_vac": 3100 / (63200 + 620 + 3100), "pop_chg": 412000 / 380000 - 1,
                "rent_chg": 1385 / 1090 - 1, "tract_income_missing": True},
        "bls": {"unemp": 0.039, "unemp_year_ago": 0.035, "employed": 208400, "employed_year_ago": 204300,
                "jobs_chg": 208400 / 204300 - 1, "month": "October 2026"},
        "permits": {"years": sorted(PERMITS), "5plus": {str(y): f for y, (_, f) in PERMITS.items()},
                    "total": {str(y): t for y, t in tot.items()}, "5plus_sum": sum(f for _, f in PERMITS.values()),
                    "per_1000_hh": sum(f for _, f in PERMITS.values()) / 161000 * 1000},
        "fmr": {"year": "FY 2027", "studio": 1102, "1": 1214, "2": 1437, "3": 1880, "4": 2150},
        "fred": {"DGS10": 0.0431, "DGS10_date": "2026-12-14", "DGS5": 0.0398},
        "quarterly": {"geography": "Riverbend Metro - Multifamily", "rows": len(QUARTERS), "forecast_rows": 1,
                      "latest_period": "2025 Q3", "asking_rent": 1551, "vacancy": 0.075, "rent_growth": 0.02,
                      "under_construction": 1730, "unread": ["Cap Rate"], "year_change": 1551 / 1520 - 1},
        "annual": {"geography": "Riverbend North", "rows": len(YEARS) + len(FORECAST), "forecast_rows": len(FORECAST),
                   "latest_period": "2025", "effective_rent": 1468, "occupancy": 0.93, "eff_rent_growth": 0.019,
                   "unread": ["Notes"]},
    }


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "responses.json").write_text(json.dumps(responses(), indent=1) + "\n")
    for y in PERMITS:
        (OUT / f"co{y}a.txt").write_text(permits_file(y))
    (OUT / "riverbend-market-quarterly.csv").write_text(quarterly_csv())
    (OUT / "riverbend-north-annual.xlsx").write_bytes(annual_xlsx())
    (OUT / "expected.json").write_text(json.dumps(expected(), indent=1) + "\n")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
