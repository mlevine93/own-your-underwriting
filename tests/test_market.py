"""Market data: public sources (oyu/market.py), a firm's own market export (oyu/market_file.py) and the Market tab.

No test goes online: a fake opener answers with the made-up responses from scripts/make_market_samples.py
(tests/fixtures/market/), and the expected values come from that script's expected.json, not from the code under test.
"""

from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.market import KEY_ENV, FetchError, Http, fetch_market
from oyu.market_file import read_market_file
from oyu.market_tab import KEY, MK_SHEET
from oyu.pipeline import process, to_workbook

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

FIX = Path(__file__).parent / "fixtures" / "market"
EXP = json.loads((FIX / "expected.json").read_text())
RESP = json.loads((FIX / "responses.json").read_text())
SAMPLES = Path(__file__).parent.parent / "samples"
TODAY = date(2026, 12, 17)
KEYS = {"census": "CENSUS-SECRET", "hud": "HUD-SECRET", "fred": "FRED-SECRET", "bls": "BLS-SECRET"}


class Fake:
    """Answers like the public services, and records every request."""

    def __init__(self, down: set[str] = frozenset()):
        self.calls: list[tuple[str, dict, bytes | None]] = []
        self.down = down

    def __call__(self, url: str, headers: dict, body: bytes | None) -> str:
        self.calls.append((url, headers, body))
        for host in self.down:
            if host in url:
                raise FetchError("couldn't connect (URLError)")
        if "geocoding.geo.census.gov" in url:
            return RESP["geocoder"]
        if "api.census.gov" in url:
            assert "key=CENSUS-SECRET" in url
            if "/data/2025/" in url:
                raise FetchError("HTTP 404")
            if "/data/2024/" in url:
                return RESP["acs2024tract"] if "tract:" in url else RESP["acs2024"]
            if "/data/2019/" in url:
                return RESP["acs2019"]
            raise FetchError("HTTP 404")
        if "api.bls.gov" in url:
            return RESP["bls"]
        if "www2.census.gov/econ/bps/County/" in url:
            f = FIX / url.rsplit("/", 1)[1]
            if not f.exists():
                raise FetchError("HTTP 404")
            return f.read_text()
        if "huduser.gov" in url:
            assert headers.get("Authorization") == "Bearer HUD-SECRET"
            return RESP["fmr"]
        if "api.stlouisfed.org/fred/series/observations" in url:
            return RESP["fred_DGS10"] if "DGS10" in url else RESP["fred_DGS5"]
        if "api.stlouisfed.org/fred/series" in url:
            return RESP["fred_series"]
        raise AssertionError(f"unexpected request {url}")


def fetch(keys=KEYS, down=frozenset(), cache=None, offline=False, fake=None):
    fake = fake or Fake(down)
    mk = fetch_market(address=EXP["address"], keys=keys, http=Http(cache, offline=offline, opener=fake), today=TODAY)
    return mk, fake


def val(mk, key):
    f = mk.get(key)
    return f.value if f else None


# ---------- public sources

def test_address_finds_county_and_tract():
    mk, _ = fetch()
    p = EXP["place"]
    assert (mk.place.state, mk.place.county, mk.place.county_name, mk.place.tract, mk.place.zip) == (
        p["state"], p["county"], p["county_name"], p["tract"], p["zip"])


def test_acs_latest_release_then_five_years_earlier():
    mk, _ = fetch()
    a = EXP["acs"]
    for k in ("pop", "households", "income", "occupied", "renters", "rent", "for_rent", "rented_vacant"):
        assert val(mk, f"acs.county.{k}") == a[k], k
    assert mk.get("acs.county.pop").vintage == a["vintage"]  # 2025 isn't out (404), so 2024 is used
    assert val(mk, "acs.county_early.pop") == 380000 and mk.get("acs.county_early.pop").vintage.startswith("2015-2019")
    # A Census "not available" code is never shown as a number; it's listed as missing.
    assert val(mk, "acs.tract.income") is None
    assert any("Median household income" in w and "Tract" in w for w, _ in mk.missing)


def test_bls_latest_month_and_a_year_earlier():
    mk, _ = fetch()
    b = EXP["bls"]
    assert val(mk, "bls.03.latest") == pytest.approx(b["unemp"])
    assert val(mk, "bls.03.year_ago") == pytest.approx(b["unemp_year_ago"])
    assert val(mk, "bls.05.latest") == b["employed"] and val(mk, "bls.05.year_ago") == b["employed_year_ago"]
    assert mk.get("bls.03.latest").vintage == b["month"]
    assert mk.get("bls.05.latest").note == "preliminary"  # the BLS footnote is kept


def test_bls_blank_month_keeps_the_reason_bls_gives():
    # Live BLS answers Oct 2025 with "-" and a footnote (the 2025 shutdown); the tab should say why it's blank.
    bls = json.loads(RESP["bls"])
    why = "Data unavailable due to the 2025 lapse in appropriations."
    for p in bls["Results"]["series"][0]["data"]:
        if (p["year"], p["period"]) == ("2025", "M10"):
            p["value"], p["footnotes"] = "-", [{"code": "X", "text": why}]

    class Blank(Fake):
        def __call__(self, url, headers, body):
            return json.dumps(bls) if "bls.gov" in url else super().__call__(url, headers, body)

    mk, _ = fetch(fake=Blank())
    assert val(mk, "bls.03.year_ago") is None
    assert mk.get("bls.03.year_ago").note == why


def test_permits_five_years_from_the_county_file():
    mk, _ = fetch()
    p = EXP["permits"]
    for y in p["years"]:
        assert val(mk, f"bps.{y}.5plus") == p["5plus"][str(y)]
        assert val(mk, f"bps.{y}.total") == p["total"][str(y)]
    assert mk.get(f"bps.{p['years'][-1]}.5plus").geography == "Riverbend County"


def test_hud_fmr_and_treasury_yields():
    mk, _ = fetch()
    f = EXP["fmr"]
    assert [val(mk, f"fmr.{b}") for b in ("studio", "1", "2", "3", "4")] == [f["studio"], f["1"], f["2"], f["3"], f["4"]]
    assert mk.get("fmr.2").vintage == f["year"]
    assert val(mk, "fred.DGS10") == pytest.approx(EXP["fred"]["DGS10"])  # the "." (no value) day is skipped
    assert mk.get("fred.DGS10").vintage == EXP["fred"]["DGS10_date"]
    assert val(mk, "fred.DGS5") == pytest.approx(EXP["fred"]["DGS5"])


def test_only_the_address_and_area_codes_leave_and_keys_never_land_anywhere(tmp_path):
    mk, fake = fetch(cache=tmp_path)
    with_address = [u for u, _, _ in fake.calls if "Example" in u]
    assert len(with_address) == 1 and "geocoding.geo.census.gov" in with_address[0]
    for f in mk.facts:  # the request shown on the tab never carries a key
        assert "SECRET" not in f.url
    for p in tmp_path.iterdir():
        assert "SECRET" not in p.read_text()
    bls_body = next(b for u, _, b in fake.calls if "api.bls.gov" in u)
    assert b"BLS-SECRET" in bls_body  # sent to BLS, nowhere else


def test_missing_keys_are_listed_with_how_to_get_one():
    mk, fake = fetch(keys={})
    assert val(mk, "bps.2025.5plus") == EXP["permits"]["5plus"]["2025"]  # no-key sources still come through
    assert val(mk, "bls.03.latest") == pytest.approx(EXP["bls"]["unemp"])  # BLS works without a key (lower daily limit)
    why = dict(mk.missing)
    assert "OYU_CENSUS_KEY" in why["Census ACS (population, households, income, renters, rents)"]
    assert "OYU_HUD_TOKEN" in why["HUD Fair Market Rents"] and "OYU_FRED_KEY" in why["Treasury yields (FRED)"]
    assert not any("api.census.gov" in u or "huduser" in u or "stlouisfed" in u for u, _, _ in fake.calls)
    assert set(KEY_ENV) == {"census", "bls", "hud", "fred"}


def test_a_source_that_is_down_is_listed_and_the_rest_still_come(tmp_path):
    mk, _ = fetch(down={"api.bls.gov"})
    assert not any(f.key.startswith("bls.") for f in mk.facts)
    assert "couldn't connect" in dict(mk.missing)["BLS county jobs and unemployment"]
    assert val(mk, "acs.county.pop") == EXP["acs"]["pop"]


def test_offline_uses_the_saved_copy_and_says_so(tmp_path):
    fetch(cache=tmp_path)
    fake = Fake(down={"census.gov", "bls.gov", "huduser", "stlouisfed"})
    mk, _ = fetch(cache=tmp_path, offline=True, fake=fake)
    assert fake.calls == []  # offline: nothing was requested
    assert val(mk, "acs.county.pop") == EXP["acs"]["pop"] and "acs" in mk.cached
    mk2, _ = fetch(offline=True)  # no saved copy at all
    assert mk2.place is None and "offline" in mk2.missing[0][1]


def test_unmatched_address_stops_and_says_why():
    class NoMatch(Fake):
        def __call__(self, url, headers, body):
            if "geocoding" in url:
                self.calls.append((url, headers, body))
                return json.dumps({"result": {"addressMatches": []}})
            return super().__call__(url, headers, body)

    mk, fake = fetch(fake=NoMatch())
    assert mk.place is None and mk.facts == []
    assert len(fake.calls) == 1 and "no match" in mk.missing[0][1]


def test_county_code_sends_no_address():
    fake = Fake()
    mk = fetch_market(county="99001", keys=KEYS, http=Http(None, opener=fake), today=TODAY)
    assert not any("geocoding" in u for u, _, _ in fake.calls)
    assert mk.place.county_name == "Riverbend County, Example State" and not mk.place.tract
    with pytest.raises(ValueError):
        fetch_market(county="9900", keys=KEYS, http=Http(None, opener=fake), today=TODAY)


# ---------- the firm's own market file

def test_quarterly_export_reads_history_and_keeps_its_forecast_labeled():
    q = EXP["quarterly"]
    mf = read_market_file((FIX / "riverbend-market-quarterly.csv").read_bytes(), "riverbend-market-quarterly.csv")
    assert mf.geography[0] == q["geography"]
    assert len(mf.rows) == q["rows"] and len(mf.forecasts) == q["forecast_rows"]
    last = mf.history[-1]
    assert last.period == q["latest_period"]
    assert last.values["asking_rent"][0] == q["asking_rent"] and last.values["vacancy"][0] == pytest.approx(q["vacancy"])
    assert last.values["rent_growth"][0] == pytest.approx(q["rent_growth"])
    assert last.values["under_construction"][0] == q["under_construction"]
    unread = " ".join(f.message for f in mf.flags if "not read" in f.message)
    assert all(u in unread for u in q["unread"])


def test_annual_export_points_converted_and_forecast_heading():
    a = EXP["annual"]
    mf = read_market_file((FIX / "riverbend-north-annual.xlsx").read_bytes(), "riverbend-north-annual.xlsx")
    assert mf.geography[0] == a["geography"]
    assert len(mf.rows) == a["rows"] and len(mf.forecasts) == a["forecast_rows"]
    last = mf.history[-1]
    assert last.period == a["latest_period"] and last.values["effective_rent"][0] == a["effective_rent"]
    assert last.values["occupancy"][0] == pytest.approx(a["occupancy"])
    assert last.values["eff_rent_growth"][0] == pytest.approx(a["eff_rent_growth"])
    assert any("percentage points" in f.message for f in mf.flags)
    assert all(u in " ".join(f.message for f in mf.flags) for u in a["unread"])


@pytest.mark.parametrize("header", ["Under Constr % of Inventory", "Under Construction (% of stock)", "Percent Under Construction",
                                    "Inventory Growth", "Deliveries as Share of Inventory", "Absorption Pct", "Inventory YoY"])
def test_a_share_or_growth_of_units_is_never_a_unit_count(header):
    mf = read_market_file(f"Period,Vacancy,{header}\n2026 Q3,5.0%,4.1\n".encode(), "m.csv")
    assert set(mf.rows[0].values) == {"vacancy"}
    assert any("not read" in f.message and header in f.message for f in mf.flags)


def test_the_unit_count_is_read_when_its_share_comes_first():
    csv = b"Period,Under Constr % of Inventory,Under Constr Units,Inventory Units,12 Mo Delivered Units,12 Mo Absorption Units,Net Deliveries\n2026 Q3,4.1,820,20000,300,250,310\n"
    row = read_market_file(csv, "m.csv").rows[0]
    assert row.values["under_construction"][0] == 820 and row.values["inventory"][0] == 20000
    assert row.values["deliveries"][0] == 300 and row.values["absorption"][0] == 250


def test_a_file_with_no_market_table_is_refused_plainly():
    with pytest.raises(ValueError, match="no table with a Period column"):
        read_market_file(b"Name,Value\nfoo,1\n", "notes.csv")


# ---------- the Market tab

def larkspur(**kw):
    f = lambda n: ((SAMPLES / n).read_bytes(), n)  # noqa: E731
    return process(rent_roll=f("larkspur-flats-rent-roll.xlsx"), t12=f("larkspur-flats-t12.xlsx"), as_of=date(2026, 11, 30), **kw)


def tab_values(ws):
    return {ws.cell(row=r, column=1).value: ws.cell(row=r, column=2).value for r in range(1, ws.max_row + 1)
            if isinstance(ws.cell(row=r, column=1).value, str)}


def build():
    mk, _ = fetch()
    rep = larkspur(market=mk, market_file=((FIX / "riverbend-market-quarterly.csv").read_bytes(), "riverbend-market-quarterly.csv"))
    return rep, to_workbook(rep)


def test_market_tab_values_with_their_sources():
    rep, data = build()
    wb = load_workbook(io.BytesIO(data), data_only=True)
    assert MK_SHEET in wb.sheetnames and wb.sheetnames.index(MK_SHEET) < wb.sheetnames.index("Unit Mix")
    ws = wb[MK_SHEET]
    v = tab_values(ws)
    a, b = EXP["acs"], EXP["bls"]
    assert v[KEY["pop"]] == a["pop"] and v[KEY["rent"]] == a["rent"]
    assert v[KEY["renter_share"]] == pytest.approx(a["renter_share"]) and v[KEY["rent_vac"]] == pytest.approx(a["rent_vac"])
    assert v[KEY["pop_chg"]] == pytest.approx(a["pop_chg"]) and v[KEY["rent_chg"]] == pytest.approx(a["rent_chg"])
    assert v[KEY["jobs_chg"]] == pytest.approx(b["jobs_chg"])
    per = next(k for k in v if k.startswith(KEY["permits_per_hh"]))
    assert v[per] == pytest.approx(EXP["permits"]["per_1000_hh"])
    # Every public number has its geography, year and source beside it, and no key in its request.
    r = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == KEY["pop"])
    assert ws.cell(row=r, column=3).value == "Riverbend County, Example State"
    assert ws.cell(row=r, column=4).value == a["vintage"] and "American Community Survey" in ws.cell(row=r, column=5).value
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "SECRET" not in text and "not endorsed or certified by the Census Bureau" in text and "FRED" in text
    assert "BLS.gov cannot vouch" in text
    # The market file: as printed, the forecast row labeled, the rent growth next to the user's own assumption.
    q = EXP["quarterly"]
    assert v[f"{KEY['file_rent']} ({q['latest_period']})"] == q["asking_rent"]
    assert v[f"{KEY['file_growth']} history period ({q['latest_period']})"] == pytest.approx(q["rent_growth"])
    assert "Forecast (your file)" in text and "Your income growth assumption (Pro Forma B6)" in v
    assert ("Market file", "riverbend-market-quarterly.csv") in [(i[0], i[1]) for i in rep.inputs]


def test_market_tab_never_changes_the_model():
    plain = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    _, data = build()
    with_mk = load_workbook(io.BytesIO(data), data_only=True)
    for sheet in ("Summary", "Quick Underwrite", "Pro Forma", "Deal Summary"):
        a, b = plain[sheet], with_mk[sheet]
        assert [[c.value for c in row] for row in a.iter_rows()] == [[c.value for c in row] for row in b.iter_rows()], sheet


@needs_lo
def test_market_formulas_recalculate():
    _, data = build()
    stored = tab_values(load_workbook(io.BytesIO(data), data_only=True)[MK_SHEET])
    calc = tab_values(recalculated(data)[MK_SHEET])
    q = EXP["quarterly"]
    assert calc[KEY["renter_share"]] == pytest.approx(EXP["acs"]["renter_share"])
    chg = next(k for k in calc if k.startswith("Asking rent change over the year in your file"))
    assert calc[chg] == pytest.approx(q["year_change"])
    for k, sv in stored.items():
        if isinstance(sv, float):
            assert calc[k] == pytest.approx(sv), k


def test_memo_and_deck_show_market_figures():
    from oyu.deck import to_pptx
    from oyu.report import Model, build_memo, to_markdown

    _, data = build()
    m = Model(data, "riverbend.xlsx")
    md = to_markdown(build_memo(m))
    assert "Market (public data and your market file)" in md
    assert "412,000" in md and f"{MK_SHEET}!B" in md
    assert "This tool includes no market data" not in md
    from pptx import Presentation

    prs = Presentation(io.BytesIO(to_pptx(m)))
    titles = [s.shapes.title.text if s.shapes.title else "" for s in prs.slides]
    texts = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
    assert "Market" in texts and "412,000" in texts, titles


# ---------- your rent roll vs public rents (Market tab + memo)
# Expected rents come from the Larkspur sample file itself (occupied units, "Occupied" or "Occupied - NTV", with a lease
# rent; bedrooms from the "1x1 / 2x2 / 3x2" unit types), and the public rents from expected.json.


def larkspur_rents() -> dict[str, tuple[int, float]]:
    ws = load_workbook(SAMPLES / "larkspur-flats-rent-roll.xlsx").active
    by: dict[str, list[float]] = {}
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row[0] and str(row[4] or "").startswith("Occupied") and row[6]:
            by.setdefault(f"{str(row[1]).split(' - ')[1][0]} bed", []).append(row[6])
            by.setdefault("All units", []).append(row[6])
    return {k: (len(v), sum(v) / len(v)) for k, v in by.items()}


def compare_rows(ws) -> list[tuple]:
    from oyu.market_tab import COMPARE_HEAD, COMPARE_TITLE

    top = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == COMPARE_TITLE)
    h = next(r for r in range(top, ws.max_row + 1) if ws.cell(row=r, column=1).value == COMPARE_HEAD[0])
    out = []
    for r in range(h + 1, ws.max_row + 1):
        if ws.cell(row=r, column=1).value in (None, ""):
            break
        out.append(tuple(ws.cell(row=r, column=c).value for c in range(1, 8)))
    return out


def test_rent_roll_next_to_hud_fmr_and_census_median_rent():
    _, data = build()
    ws = load_workbook(io.BytesIO(data), data_only=True)[MK_SHEET]
    want, fmr = larkspur_rents(), EXP["fmr"]
    rows = compare_rows(ws)
    by_bed = {r[0]: r for r in rows if r[0] != "All units"}
    assert list(by_bed) == ["1 bed", "2 bed", "3 bed"]
    for label, key in (("1 bed", "1"), ("2 bed", "2"), ("3 bed", "3")):
        n, avg = want[label]
        _, units, rent, public, pub, diff, pct = by_bed[label]
        assert units == n and rent == pytest.approx(avg)
        assert pub == fmr[key] and fmr["year"] in public and "HUD Fair Market Rent" in public
        assert diff == pytest.approx(avg - fmr[key]) and pct == pytest.approx(avg / fmr[key] - 1)
    alls = [r for r in rows if r[0] == "All units"]
    n, avg = want["All units"]
    assert avg == pytest.approx(EXP_RR["inplace_rent_occupied"] / EXP_RR["occupied"])
    county = alls[0]
    assert county[1] == n and county[2] == pytest.approx(avg) and county[4] == EXP["acs"]["rent"]
    assert "Census median gross rent, county" in county[3] and EXP["acs"]["vintage"] in county[3]
    assert county[6] == pytest.approx(avg / EXP["acs"]["rent"] - 1)
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "gross rents" in text and "contract rents" in text and "not comps" in text


EXP_RR = json.loads((SAMPLES / "expected.json").read_text())["rent_roll"]


def test_rent_compare_blank_with_the_reason_when_hud_is_missing():
    mk, _ = fetch(keys={k: v for k, v in KEYS.items() if k != "hud"})
    ws = load_workbook(io.BytesIO(to_workbook(larkspur(market=mk))), data_only=True)[MK_SHEET]
    rows = compare_rows(ws)
    for r in rows:
        if r[0] != "All units":
            assert r[4] is None and r[5] is None and r[6] is None  # nothing in place of the missing figure
            assert "not pulled" in r[3]
    county = next(r for r in rows if r[0] == "All units")
    assert county[4] == EXP["acs"]["rent"]


def test_no_rent_compare_with_only_a_market_file():
    from oyu.market_tab import COMPARE_TITLE

    rep = larkspur(market_file=((FIX / "riverbend-market-quarterly.csv").read_bytes(), "riverbend-market-quarterly.csv"))
    ws = load_workbook(io.BytesIO(to_workbook(rep)), data_only=True)[MK_SHEET]
    assert not any(ws.cell(row=r, column=1).value == COMPARE_TITLE for r in range(1, ws.max_row + 1))


@needs_lo
def test_rent_compare_recalculates():
    _, data = build()
    stored = compare_rows(load_workbook(io.BytesIO(data), data_only=True)[MK_SHEET])
    calc = compare_rows(recalculated(data)[MK_SHEET])
    assert len(stored) == len(calc)
    for s, c in zip(stored, calc):
        for a, b in zip(s, c):
            assert b == pytest.approx(a) if isinstance(a, float) else b == a


def test_memo_shows_the_rent_compare_and_says_where_market_figures_come_from():
    from oyu.report import Model, build_memo, to_markdown

    _, data = build()
    md = to_markdown(build_memo(Model(data, "riverbend.xlsx")))
    n, avg = larkspur_rents()["2 bed"]
    assert "Your rents vs public rent figures" in md
    assert f"{avg / EXP['fmr']['2'] - 1:+.1%}" in md and "gross rents" in md
    assert "nothing here is market data" not in md and "each with its source on the Market tab" in md
    plain = to_markdown(build_memo(Model(to_workbook(larkspur()), "plain.xlsx")))
    assert "nothing here is market data" in plain and "Your rents vs public rent figures" not in plain


# ---------- the self-host web page


def web_files():
    return {"rent_roll": ("rr.xlsx", (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()),
            "t12": ("t12.xlsx", (SAMPLES / "larkspur-flats-t12.xlsx").read_bytes())}


def test_web_page_offers_market_data_and_says_what_leaves(monkeypatch):
    from fastapi.testclient import TestClient

    from oyu.web import app, render_page

    for v in KEY_ENV.values():
        monkeypatch.delenv(v, raising=False)
    monkeypatch.setenv("OYU_CENSUS_KEY", "CENSUS-SECRET")
    page = TestClient(app).get("/").text
    for name in ("market_address", "market_county", "market_consent", "market_file"):
        assert f'name="{name}"' in page
    assert "The address goes to the U.S. Census geocoder" in page and "never leave this computer" in page
    assert "Census key found" in page and "HUD token not set" in page and "OYU_HUD_TOKEN" in page
    assert "CENSUS-SECRET" not in page  # the key itself is never shown
    hosted = render_page(scrub=False, scans=False)  # how the hosted app draws its page
    assert 'name="market_address"' not in hosted and 'name="market_file"' not in hosted


def test_web_fetches_only_with_the_box_ticked(monkeypatch):
    from fastapi.testclient import TestClient

    import oyu.market as market
    from oyu.web import app

    asked = []

    def fake_fetch(address=None, county=None, keys=None, http=None, today=None):
        asked.append((address, county))
        return fetch()[0]

    monkeypatch.setattr(market, "fetch_market", fake_fetch)
    c = TestClient(app)
    r = c.post("/process", files=web_files(), data={"market_address": EXP["address"]})
    assert r.status_code == 422 and "Fetch public data" in r.text and not asked
    r = c.post("/process", files=web_files(), data={"market_address": EXP["address"], "market_county": "99001", "market_consent": "1"})
    assert r.status_code == 422 and not asked
    r = c.post("/process", files=web_files(), data={"market_county": "123", "market_consent": "1"})
    assert r.status_code == 422 and "5-digit" in r.text
    r = c.post("/process", files=web_files(), data={"market_address": EXP["address"], "market_consent": "1"})
    assert r.status_code == 200 and asked[-1] == (EXP["address"], None)
    ws = load_workbook(io.BytesIO(r.content), data_only=True)[MK_SHEET]
    assert tab_values(ws)[KEY["pop"]] == EXP["acs"]["pop"]
    assert [x[0] for x in compare_rows(ws)][:3] == ["1 bed", "2 bed", "3 bed"]
    # Review never goes online, even with the box ticked.
    n = len(asked)
    r = c.post("/api/review", files=web_files(), data={"market_address": EXP["address"], "market_consent": "1"})
    assert r.status_code == 200 and len(asked) == n


def test_web_market_file_alone_goes_nowhere(monkeypatch):
    from fastapi.testclient import TestClient

    import oyu.market as market
    from oyu.web import app

    monkeypatch.setattr(market, "fetch_market", lambda *a, **k: pytest.fail("nothing should be fetched"))
    files = web_files() | {"market_file": ("riverbend-market-quarterly.csv", (FIX / "riverbend-market-quarterly.csv").read_bytes())}
    r = TestClient(app).post("/process", files=files)
    assert r.status_code == 200
    v = tab_values(load_workbook(io.BytesIO(r.content), data_only=True)[MK_SHEET])
    q = EXP["quarterly"]
    assert v[f"{KEY['file_rent']} ({q['latest_period']})"] == q["asking_rent"]
    files["market_file"] = ("market.pdf", b"%PDF-1.4")
    r = TestClient(app).post("/process", files=files)
    assert r.status_code == 422 and "market export" in r.text
