"""Market data from free public sources, pulled in only when you ask (an address or a county code).

What leaves your machine: the property address goes to the U.S. Census geocoder (to find the county and tract), and
the county / tract codes go to the Census, BLS, HUD and FRED data services. Your rent roll, T-12 and other files never
do. Nothing is fetched unless you give an address or a county code.

Every number keeps its source, its geography and its data year or date. Nothing here is estimated, forecast or filled
in: a source that can't be reached, needs a key you haven't set, or has no figure for this place is listed under
"What's missing and why" on the Market tab, with the reason. Rent growth is never forecast here: it comes from your own
market file (oyu/market_file.py) or your own typed assumption (Pro Forma B6).

Sources (terms checked Dec 2026):
- Census geocoder: no key.  https://geocoding.geo.census.gov/geocoder/
- Census ACS 5-year: free key required ("An API key must be used with all data queries").  OYU_CENSUS_KEY
- BLS LAUS (county jobs / unemployment): works without a key (25 queries a day); a free key raises it to 500.  OYU_BLS_KEY
- Census Building Permits Survey, county annual files: no key.  https://www2.census.gov/econ/bps/County/
- HUD Fair Market Rents API: free access token required.  OYU_HUD_TOKEN
- FRED (Treasury yields): free key required.  OYU_FRED_KEY
Keys are read from the environment (or passed in); they are never written to a workbook, a cache file or a log.
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import time
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Callable
from urllib.parse import quote, urlencode

from .model import Flag

# Notices the sources ask apps to show (Census and FRED terms of service; BLS terms ask for this statement and the date).
NOTICES = [
    "This product uses the Census Bureau Data API but is not endorsed or certified by the Census Bureau.",
    "This product uses the FRED® API but is not endorsed or certified by the Federal Reserve Bank of St. Louis. "
    "FRED terms of use: https://fred.stlouisfed.org/docs/api/terms_of_use.html",
    "BLS.gov cannot vouch for the data or analyses derived from these data after the data have been retrieved from BLS.gov.",
]

KEY_ENV = {"census": "OYU_CENSUS_KEY", "bls": "OYU_BLS_KEY", "hud": "OYU_HUD_TOKEN", "fred": "OYU_FRED_KEY"}
KEY_HELP = {
    "census": "a free Census API key (https://www.census.gov/data/developers/api-key.html), set as OYU_CENSUS_KEY",
    "hud": "a free HUD USER API token (https://www.huduser.gov/portal/dataset/fmr-api.html), set as OYU_HUD_TOKEN",
    "fred": "a free FRED API key (https://fredaccount.stlouisfed.org/apikeys), set as OYU_FRED_KEY",
}

SRC_GEO = "U.S. Census Bureau Geocoder"
SRC_ACS = "U.S. Census Bureau, American Community Survey 5-year estimates"
SRC_LAUS = "U.S. Bureau of Labor Statistics, Local Area Unemployment Statistics (not seasonally adjusted)"
SRC_BPS = "U.S. Census Bureau, Building Permits Survey (county annual)"
SRC_FMR = "U.S. Dept. of Housing and Urban Development (HUD), Fair Market Rents"
SRC_FRED = "Board of Governors of the Federal Reserve System (H.15), via FRED, Federal Reserve Bank of St. Louis"

GEOCODER = "https://geocoding.geo.census.gov/geocoder/geographies/onelineaddress"
ACS = "https://api.census.gov/data/{year}/acs/acs5"
BLS = "https://api.bls.gov/publicAPI/v2/timeseries/data/"
BPS = "https://www2.census.gov/econ/bps/County/co{year}a.txt"
FMR = "https://www.huduser.gov/hudapi/public/fmr/data/{entity}"
FRED_OBS = "https://api.stlouisfed.org/fred/series/observations"
FRED_SERIES = "https://api.stlouisfed.org/fred/series"

# ACS detailed-table variables (5-year). Census publishes negative codes like -666666666 for "not available".
ACS_VARS = {
    "pop": ("B01003_001E", "Population"),
    "households": ("B11001_001E", "Households"),
    "income": ("B19013_001E", "Median household income ($)"),
    "occupied": ("B25003_001E", "Occupied homes"),
    "renters": ("B25003_003E", "Renter-occupied homes"),
    "rent": ("B25064_001E", "Median gross rent ($ per month)"),
    "for_rent": ("B25004_002E", "Vacant homes for rent"),
    "rented_vacant": ("B25004_003E", "Vacant homes rented, not yet occupied"),
}
# Latest 5-year release first. A year the API doesn't have yet answers 404 and the next one is tried.
ACS_YEARS_BACK = 4
# LAUS measure codes (BLS la.measure): 03 unemployment rate, 04 unemployed, 05 employed, 06 labor force.
LAUS = {"03": "Unemployment rate", "05": "Employed residents", "06": "Labor force"}
FRED_IDS = {"DGS10": "10-year Treasury yield", "DGS5": "5-year Treasury yield"}
FMR_BEDS = [("Efficiency", "studio"), ("One-Bedroom", "1 bedroom"), ("Two-Bedroom", "2 bedrooms"),
            ("Three-Bedroom", "3 bedrooms"), ("Four-Bedroom", "4 bedrooms")]
PERMIT_YEARS = 5


class FetchError(Exception):
    """A source couldn't be reached or didn't answer usefully. The message is plain English, never a key."""


@dataclass
class Place:
    how: str  # "address" or "county code"
    state: str  # 2-digit FIPS
    county: str  # 3-digit FIPS
    county_name: str = ""
    tract: str = ""  # 6-digit, only from an address
    matched_address: str = ""
    zip: str = ""
    lat: float | None = None
    lon: float | None = None

    @property
    def fips(self) -> str:
        return self.state + self.county


@dataclass
class Fact:
    key: str  # stable id, e.g. "acs.county.pop"
    section: str
    label: str
    value: float | str | None
    fmt: str  # Excel number format
    geography: str
    vintage: str  # data year or date
    source: str
    url: str = ""  # the request, with any key removed
    note: str = ""


@dataclass
class Market:
    place: Place | None = None
    facts: list[Fact] = field(default_factory=list)
    missing: list[tuple[str, str]] = field(default_factory=list)  # (what, why)
    flags: list[Flag] = field(default_factory=list)
    fetched: str = ""  # date the public data was pulled (or "" when nothing was fetched)
    file: object | None = None  # a firm's own market export, read by oyu/market_file.py (MarketFile)
    cached: list[str] = field(default_factory=list)  # sources answered from the saved copy on this machine

    def get(self, key: str) -> Fact | None:
        return next((f for f in self.facts if f.key == key), None)


# ---------------------------------------------------------------- HTTP with a cache


class Http:
    """GET / POST with an on-disk cache of responses (cache_dir None = memory only). Keys are passed separately so
    they never reach the cache key, the cache file or an error message."""

    def __init__(self, cache_dir: Path | str | None = None, ttl_days: float = 30, offline: bool = False,
                 opener: Callable[[str, dict, bytes | None], str] | None = None, timeout: float = 20):
        self.cache_dir = Path(cache_dir) if cache_dir else None
        self.ttl = ttl_days * 86400
        self.offline = offline
        self.opener = opener or self._urlopen
        self.timeout = timeout
        self.memory: dict[str, tuple[float, str]] = {}
        self.from_cache: set[str] = set()

    def _urlopen(self, url: str, headers: dict, body: bytes | None) -> str:
        from urllib.error import HTTPError, URLError
        from urllib.request import Request, urlopen

        req = Request(url, data=body, headers={"User-Agent": "own-your-underwriting", **headers})
        try:
            with urlopen(req, timeout=self.timeout) as r:
                return r.read().decode("utf-8", "replace")
        except HTTPError as e:
            raise FetchError(f"HTTP {e.code}") from None
        except (URLError, TimeoutError, OSError) as e:
            raise FetchError(f"couldn't connect ({type(e).__name__})") from None

    def _path(self, k: str) -> Path | None:
        return self.cache_dir / f"{k}.json" if self.cache_dir else None

    def fetch(self, url: str, secret: dict[str, str] | None = None, headers: dict | None = None,
              body: dict | None = None, secret_body: dict | None = None, tag: str = "") -> str:
        """url / body without keys; `secret` (query params), `headers` and `secret_body` carry keys."""
        k = hashlib.sha256((url + "\n" + json.dumps(body or {}, sort_keys=True)).encode()).hexdigest()[:32]
        now = time.time()
        saved = self.memory.get(k)
        p = self._path(k)
        if saved is None and p and p.exists():
            try:
                d = json.loads(p.read_text())
                saved = (float(d["at"]), d["text"] if "text" in d else None)  # None = the source said 404 (not published yet)
            except (ValueError, KeyError, OSError):
                saved = None
        if saved and (now - saved[0] < self.ttl or self.offline):
            if saved[1] is None:
                raise FetchError("HTTP 404")
            self.from_cache.add(tag)
            return saved[1]
        if self.offline:
            raise FetchError("offline, and no saved copy on this machine")
        full = url + (("&" if "?" in url else "?") + urlencode(secret) if secret else "")
        data = json.dumps({**(body or {}), **(secret_body or {})}).encode() if body is not None else None
        hdrs = dict(headers or {})
        if data is not None:
            hdrs["Content-Type"] = "application/json"
        try:
            text = self.opener(full, hdrs, data)
        except FetchError as e:
            if "HTTP 404" in str(e):  # remembered, so the next (or an offline) run doesn't ask again
                self._save(k, p, now, None)
            elif saved and saved[1] is not None:  # stale but better than nothing; said on the tab
                self.from_cache.add(tag)
                return saved[1]
            raise
        self._save(k, p, now, text)
        return text

    def _save(self, k: str, p: Path | None, now: float, text: str | None) -> None:
        self.memory[k] = (now, text)  # type: ignore[assignment]
        if p:
            try:
                p.parent.mkdir(parents=True, exist_ok=True)
                p.write_text(json.dumps({"at": now} if text is None else {"at": now, "text": text}))
            except OSError:
                pass  # a cache we can't write is not a reason to fail


def default_cache_dir() -> Path:
    return Path(os.environ.get("OYU_MARKET_CACHE") or Path.home() / ".cache" / "oyu" / "market")


def keys_from_env() -> dict[str, str]:
    return {k: os.environ[v] for k, v in KEY_ENV.items() if os.environ.get(v)}


# ---------------------------------------------------------------- the sources


def geocode(http: Http, address: str) -> Place:
    url = f"{GEOCODER}?" + urlencode({"address": address, "benchmark": "Public_AR_Current", "vintage": "Current_Current",
                                       "format": "json"})
    d = json.loads(http.fetch(url, tag="geocoder"))
    matches = (d.get("result") or {}).get("addressMatches") or []
    if not matches:
        raise FetchError("the Census geocoder found no match for that address (check the spelling, or give the county code)")
    if len(matches) > 1:
        raise FetchError(f"the Census geocoder found {len(matches)} possible matches; give the full street address with city, "
                         "state and ZIP, or the county code")
    m = matches[0]
    geos = m.get("geographies") or {}
    county = _layer(geos, "Counties")
    tract = _layer(geos, "Census Tracts")
    if not county:
        raise FetchError("the Census geocoder matched the address but returned no county")
    comp = m.get("addressComponents") or {}
    co = m.get("coordinates") or {}
    return Place("address", str(county["STATE"]).zfill(2), str(county["COUNTY"]).zfill(3), county.get("NAME", ""),
                 str(tract.get("TRACT", "")) if tract else "", m.get("matchedAddress", ""), str(comp.get("zip", "")),
                 co.get("y"), co.get("x"))


def _layer(geos: dict, name: str) -> dict | None:
    for k, v in geos.items():
        if k.lower() == name.lower() and v:
            return v[0]
    return None


def _acs_num(raw) -> float | None:
    try:
        v = float(raw)
    except (TypeError, ValueError):
        return None
    return None if v < 0 else v  # Census uses large negative codes for "not available"


def fetch_acs(http: Http, place: Place, key: str, today: date, mk: Market) -> None:
    get = "NAME," + ",".join(v for v, _ in ACS_VARS.values())
    geos = [("county", f"county:{place.county}", f"state:{place.state}")]
    if place.tract:
        geos.append(("tract", f"tract:{place.tract}", f"state:{place.state} county:{place.county}"))
    year, rows = None, {}
    for y in range(today.year - 1, today.year - 1 - ACS_YEARS_BACK, -1):
        try:
            rows["county"] = _acs_rows(http, y, geos[0][1], geos[0][2], get, key)
            year = y
            break
        except FetchError as e:
            if "404" not in str(e) and "400" not in str(e):
                raise
    if year is None:
        raise FetchError(f"no ACS 5-year release found for {today.year - ACS_YEARS_BACK}-{today.year - 1}")
    for scope, f, i in geos[1:]:
        try:
            rows[scope] = _acs_rows(http, year, f, i, get, key)
        except FetchError as e:
            mk.missing.append((f"ACS figures for census tract {place.tract}", str(e)))
    vintage = f"{year - 4}-{year} (5-year estimates)"
    for scope, row in rows.items():
        geo = row.get("NAME", "") or (f"Tract {place.tract}" if scope == "tract" else place.county_name)
        url = f"{ACS.format(year=year)}?get={get}&for={geos[0][1] if scope == 'county' else geos[1][1]}"
        for k, (var, label) in ACS_VARS.items():
            v = _acs_num(row.get(var))
            if v is None:
                mk.missing.append((f"{label}, {geo}", f"the ACS {vintage} shows no estimate for this geography"))
            mk.facts.append(Fact(f"acs.{scope}.{k}", "People and homes", label, v,
                                 "$#,##0" if "$" in label else "#,##0", geo, vintage, SRC_ACS, url))
    # The same county figures five years earlier (no overlap between the two 5-year windows): change over time.
    early = year - 5
    try:
        row = _acs_rows(http, early, geos[0][1], geos[0][2], get, key)
        geo = row.get("NAME", "") or place.county_name
        for k in ("pop", "households", "income", "rent"):
            var, label = ACS_VARS[k]
            mk.facts.append(Fact(f"acs.county_early.{k}", "People and homes", label, _acs_num(row.get(var)),
                                 "$#,##0" if "$" in label else "#,##0", geo, f"{early - 4}-{early} (5-year estimates)", SRC_ACS,
                                 f"{ACS.format(year=early)}?get={get}&for={geos[0][1]}"))
    except FetchError as e:
        mk.missing.append((f"ACS {early - 4}-{early} county figures (for change over time)", str(e)))


def _acs_rows(http: Http, year: int, for_: str, in_: str, get: str, key: str) -> dict:
    url = f"{ACS.format(year=year)}?get={get}&for={quote(for_, safe=':')}&in={quote(in_, safe=':')}"
    text = http.fetch(url, secret={"key": key}, tag="acs")
    try:
        data = json.loads(text)
    except ValueError:
        raise FetchError("the Census API answered with something other than data (often an invalid or unregistered key)") from None
    if not isinstance(data, list) or len(data) < 2:
        raise FetchError("the Census API returned no rows for this geography")
    return dict(zip(data[0], data[1]))


def fetch_laus(http: Http, place: Place, key: str | None, today: date, mk: Market) -> None:
    area = f"CN{place.fips}00000000"
    ids = [f"LAU{area}{code}" for code in LAUS]
    body = {"seriesid": ids, "startyear": str(today.year - 2), "endyear": str(today.year)}
    text = http.fetch(BLS, body=body, secret_body={"registrationkey": key} if key else None, tag="bls")
    try:
        d = json.loads(text)
    except ValueError:
        raise FetchError("BLS answered with something other than data") from None
    if d.get("status") != "REQUEST_SUCCEEDED":
        msg = " ".join(d.get("message") or [])[:160]
        raise FetchError(f"BLS refused the request ({msg or d.get('status')})")
    geo = place.county_name or f"County {place.fips}"
    for s in (d.get("Results") or {}).get("series") or []:
        code = s.get("seriesID", "")[-2:]
        label = LAUS.get(code)
        pts = [p for p in s.get("data") or [] if str(p.get("period", "")).startswith("M") and p.get("period") != "M13"]
        if not label or not pts:
            mk.missing.append((f"{label or code}, {geo}", "BLS returned no monthly values for this county"))
            continue
        pts.sort(key=lambda p: (int(p["year"]), int(p["period"][1:])), reverse=True)
        latest = pts[0]
        prior = next((p for p in pts if p["period"] == latest["period"] and int(p["year"]) == int(latest["year"]) - 1), None)
        for when, p in (("latest", latest), ("year_ago", prior)):
            if p is None:
                mk.missing.append((f"{label}, a year before {latest['periodName']} {latest['year']}", "BLS returned no value for that month"))
                continue
            v = _acs_num(str(p.get("value", "")).replace(",", ""))
            if v is not None and code == "03":
                v /= 100
            fns = [fn for fn in p.get("footnotes") or [] if fn]
            prelim = any(fn.get("code") == "P" for fn in fns)
            # A blank month comes with BLS's reason (e.g. Oct 2025: "Data unavailable due to the 2025 lapse in appropriations.")
            why = "; ".join(str(fn["text"]).strip() for fn in fns if fn.get("text")) if v is None else ""
            mk.facts.append(Fact(f"bls.{code}.{when}", "Jobs", label, v, "0.0%" if code == "03" else "#,##0", geo,
                                 f"{p['periodName']} {p['year']}", SRC_LAUS, f"{BLS} series {s['seriesID']}",
                                 why or ("preliminary" if prelim else "")))


def fetch_permits(http: Http, place: Place, today: date, mk: Market) -> None:
    found = 0
    for y in range(today.year, today.year - PERMIT_YEARS - 3, -1):
        if found == PERMIT_YEARS:
            break
        url = BPS.format(year=y)
        try:
            text = http.fetch(url, tag="permits")
        except FetchError as e:
            if "404" in str(e):
                continue  # this year's annual file isn't out yet
            raise
        row, cols = _bps_row(text, place)
        if cols is None:
            raise FetchError(f"the {y} county permits file isn't laid out as expected (header not found)")
        if row is None:
            mk.missing.append((f"Building permits {y}", f"county {place.fips} isn't in the {y} county file"))
            found += 1
            continue
        geo = (row[5].strip() if len(row) > 5 else "") or place.county_name
        total = sum(_acs_num(row[c]) or 0 for c in cols.values())
        mk.facts.append(Fact(f"bps.{y}.total", "New supply", "Homes permitted, all building sizes", total, "#,##0", geo, str(y),
                             SRC_BPS, url, "Census estimates, including imputation for places that didn't report"))
        mk.facts.append(Fact(f"bps.{y}.5plus", "New supply", "Homes permitted in buildings of 5+ units", _acs_num(row[cols["5+"]]),
                             "#,##0", geo, str(y), SRC_BPS, url, "the apartment pipeline's leading edge: permits, not starts or deliveries"))
        found += 1
    if not found:
        raise FetchError("no county annual permits file could be read")


def _bps_row(text: str, place: Place) -> tuple[list[str] | None, dict[str, int] | None]:
    """The county's row and the 'Units' column of each building-size group (the first, estimated set of groups)."""
    lines = list(csv.reader(io.StringIO(text)))
    if len(lines) < 3:
        return None, None
    top, sub = lines[0], lines[1]
    cols: dict[str, int] = {}
    for i, lab in enumerate(top):
        t = lab.strip().lower()
        for key, words in (("1", "1-unit"), ("2", "2-units"), ("3-4", "3-4 units"), ("5+", "5+ units")):
            if t == words and key not in cols:
                u = next((j for j in range(i, min(i + 3, len(sub))) if sub[j].strip().lower() == "units"), None)
                if u is not None:
                    cols[key] = u
    if len(cols) != 4:
        return None, None
    for r in lines[2:]:
        if len(r) > max(cols.values()) and r[1].strip().zfill(2) == place.state and r[2].strip().zfill(3) == place.county:
            return r, cols
    return None, cols


def fetch_fmr(http: Http, place: Place, token: str, mk: Market) -> None:
    url = FMR.format(entity=f"{place.fips}99999")
    text = http.fetch(url, headers={"Authorization": f"Bearer {token}"}, tag="hud")
    try:
        d = (json.loads(text) or {}).get("data") or {}
    except ValueError:
        raise FetchError("HUD answered with something other than data (often an invalid token)") from None
    basic = d.get("basicdata")
    year = str(d.get("year") or "")
    area = d.get("area_name") or d.get("metro_name") or d.get("county_name") or place.county_name
    if isinstance(basic, list):  # Small Area FMRs: one set per ZIP code
        z = next((b for b in basic if str(b.get("zip_code", "")) == place.zip and place.zip), None)
        if z is None:
            raise FetchError("HUD sets Fair Market Rents by ZIP code here and the property's ZIP wasn't known or listed "
                             "(give the full address)")
        basic, area = z, f"ZIP {place.zip} ({area})"
        year = str(z.get("year") or year)
    if not isinstance(basic, dict):
        raise FetchError("HUD returned no rents for this county")
    for k, beds in FMR_BEDS:
        mk.facts.append(Fact(f"fmr.{beds.split()[0]}", "Rents", f"HUD Fair Market Rent, {beds} ($ per month)", _acs_num(basic.get(k)),
                             "$#,##0", area, f"FY {year}" if year else "", SRC_FMR, url,
                             "40th percentile gross rent (rent + utilities) for recent movers; a program limit, not a market comp"))


def fetch_fred(http: Http, key: str, mk: Market) -> None:
    for sid, label in FRED_IDS.items():
        info = json.loads(http.fetch(f"{FRED_SERIES}?series_id={sid}&file_type=json", secret={"api_key": key}, tag="fred"))
        notes = " ".join(s.get("notes", "") for s in info.get("seriess") or [])
        if "copyright" in notes.lower():  # FRED terms: third-party copyrighted series need the owner's permission
            mk.missing.append((label, "FRED marks this series as copyrighted by its owner, so it isn't pulled"))
            continue
        url = f"{FRED_OBS}?series_id={sid}&file_type=json&sort_order=desc&limit=10"
        obs = json.loads(http.fetch(url, secret={"api_key": key}, tag="fred")).get("observations") or []
        o = next((o for o in obs if _acs_num(o.get("value")) is not None), None)
        if o is None:
            mk.missing.append((label, "FRED returned no recent value"))
            continue
        mk.facts.append(Fact(f"fred.{sid}", "Rates", label, float(o["value"]) / 100, "0.00%", "United States", o["date"], SRC_FRED,
                             f"{FRED_OBS}?series_id={sid}", f"FRED series {sid}, daily"))


# ---------------------------------------------------------------- one call


def fetch_market(address: str | None = None, county: str | None = None, keys: dict[str, str] | None = None,
                 http: Http | None = None, today: date | None = None) -> Market:
    """Pull every public source we can for an address (or a 5-digit county FIPS code). A source that fails is listed
    in Market.missing with the reason; the others still come through."""
    keys = keys_from_env() if keys is None else keys
    http = http or Http(default_cache_dir())
    today = today or date.today()
    mk = Market(fetched=today.isoformat())
    if address:
        try:
            mk.place = geocode(http, address)
        except FetchError as e:
            mk.missing.append(("Where the property is (county and tract)", f"Census geocoder: {e}"))
            mk.flags.append(Flag("warning", "market", f"Market data: couldn't place the address ({e}). Nothing else was fetched."))
            return mk
    elif county:
        c = county.strip()
        if not (len(c) == 5 and c.isdigit()):
            raise ValueError("The county code is the 5-digit FIPS code (2-digit state + 3-digit county), e.g. 06075.")
        mk.place = Place("county code", c[:2], c[2:])
    else:
        return mk
    place = mk.place
    steps: list[tuple[str, str | None, Callable[[], None]]] = [
        ("Census ACS (population, households, income, renters, rents)", "census", lambda: fetch_acs(http, place, keys["census"], today, mk)),
        ("BLS county jobs and unemployment", None, lambda: fetch_laus(http, place, keys.get("bls"), today, mk)),
        ("Census building permits (new supply)", None, lambda: fetch_permits(http, place, today, mk)),
        ("HUD Fair Market Rents", "hud", lambda: fetch_fmr(http, place, keys["hud"], mk)),
        ("Treasury yields (FRED)", "fred", lambda: fetch_fred(http, keys["fred"], mk)),
    ]
    for what, need, run in steps:
        if need and not keys.get(need):
            mk.missing.append((what, f"needs {KEY_HELP[need]}"))
            continue
        try:
            run()
        except FetchError as e:
            mk.missing.append((what, str(e)))
        except (ValueError, KeyError, TypeError, IndexError) as e:  # an answer in a shape we don't read: say so, keep going
            mk.missing.append((what, f"the answer wasn't in the shape we read ({type(e).__name__})"))
    if not place.county_name:  # a county code given directly: take the name the sources printed
        place.county_name = next((f.geography for f in mk.facts if f.key.startswith("acs.county.")), "")
    mk.cached = sorted(t for t in http.from_cache if t)
    if mk.missing:
        mk.flags.append(Flag("info", "market", f"Market data: {len(mk.missing)} item(s) not pulled; the Market tab lists each with the reason."))
    return mk
