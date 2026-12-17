"""The "Market" tab: free public data for the property's county (and tract), plus the firm's own market file.

Every value is as the source published it (blue), with its geography, data year or date, source and the request it
came from (keys removed). Computed rows (renter share, rental vacancy, change over time, permits per 1,000 households)
are live formulas over those cells (black), each saying what it divides by what. Nothing on this tab feeds the model,
and nothing is forecast: rent growth is whatever your market file prints, next to your own typed assumption.
"""

from __future__ import annotations

import re

from .market import NOTICES, Market
from .workbook import (
    BLACK,
    COUNT,
    MONEY,
    PCT_DIFF,
    GREY,
    NAVY,
    PF_SHEET,
    SECTION_FILL,
    UW_SHEET,
    Book,
    Ctx,
    _font,
    _header_row,
    _print_setup,
    _title_block,
    _widths,
    q,
)

MK_SHEET = "Market"
HEAD = ["Measure", "Value", "Geography", "Data year or date", "Source", "Note", "Request (keys removed)"]
SECTIONS = ["People and homes", "Jobs", "New supply", "Rents", "Rates"]

# Row labels the IC memo and deck read (oyu/report.py market_figs). Keep these words if a label changes.
KEY = {
    "pop": "Population, county",
    "pop_chg": "Population change, county",
    "hh_chg": "Household change, county",
    "income": "Median household income ($), county",
    "renter_share": "Renter share of occupied homes, county",
    "rent_vac": "Rental vacancy rate, county",
    "rent": "Median gross rent ($ per month), county",
    "rent_chg": "Median gross rent change, county",
    "unemp": "Unemployment rate, county",
    "jobs_chg": "Employed residents, change over the year",
    "permits_5": "Homes permitted in 5+ unit buildings, last",
    "permits_per_hh": "5+ unit homes permitted per 1,000 households",
    "fmr2": "HUD Fair Market Rent, 2 bedrooms",
    "t10": "10-year Treasury yield",
    "file_rent": "Asking rent per unit, latest in your market file",
    "file_growth": "Rent growth printed in your market file, latest",
    "file_eff_rent": "Effective rent per unit, latest in your market file",
    "file_vac": "Vacancy, latest in your market file",
    "file_occ": "Occupancy, latest in your market file",
    "file_uc": "Under construction (units), latest in your market file",
}
SHORT = {"pop": "Population", "pop_chg": "Population change", "hh_chg": "Household change", "income": "Median HH income",
         "renter_share": "Renter share", "rent_vac": "Rental vacancy", "rent": "Median gross rent", "rent_chg": "Median rent change",
         "unemp": "Unemployment", "jobs_chg": "Job change (1 yr)", "permits_5": "5+ unit permits", "permits_per_hh": "5+ permits per 1k HH",
         "fmr2": "HUD FMR, 2 bed", "t10": "10-yr Treasury", "file_rent": "Asking rent (your file)",
         "file_growth": "Rent growth (your file)", "file_eff_rent": "Effective rent (your file)", "file_vac": "Vacancy (your file)",
         "file_occ": "Occupancy (your file)", "file_uc": "Under construction (your file)"}

SCOPE = {"acs.county.": "county", "acs.tract.": "census tract", "acs.county_early.": "county, earlier"}


def _label(f) -> str:
    for pre, scope in SCOPE.items():
        if f.key.startswith(pre):
            return f"{f.label}, {scope}" if scope != "county, earlier" else f"Earlier: {f.label}, county"
    if f.key.startswith("bls."):
        return f"{f.label}, county" + (" (a year earlier)" if f.key.endswith("year_ago") else "")
    if f.key.startswith("bps."):
        return f"{f.label} ({f.vintage})"
    return f.label


def market_tab(book: Book, ctx: Ctx) -> None:
    mk: Market = ctx.report.market  # type: ignore[assignment]
    ws = book.sheet(MK_SHEET, grid=False)
    _title_block(book, ws, ctx, "Market: public data for the property's area, and your own market file", len(HEAD))
    ws.cell(row=5, column=1, value=(
        "Blue = as the source published it (geography, year and source beside each). Black = computed here from those cells. "
        "Nothing on this tab feeds the model and nothing here is a forecast.")).font = _font(GREY, italic=True)
    r = 7
    row_of: dict[str, int] = {}
    val: dict[str, float | None] = {}

    def section(title: str) -> None:
        nonlocal r
        r = _section(ws, r, title)

    def computed(label: str, f: str, cached, fmt: str, how: str, geo: str = "", when: str = "") -> int:
        nonlocal r
        ws.cell(row=r, column=1, value=label)
        book.formula(ws, r, 2, f, cached, fmt)
        ws.cell(row=r, column=3, value=geo)
        ws.cell(row=r, column=4, value=when)
        ws.cell(row=r, column=5, value="Computed on this tab").font = _font(GREY)
        ws.cell(row=r, column=6, value=how).font = _font(GREY, italic=True)
        r += 1
        return r - 1

    place = mk.place
    if place or mk.fetched:
        section("Where (public data)")
        for lab, v in (("Matched address", place.matched_address if place else ""),
                       ("County", f"{place.county_name} (FIPS {place.fips})" if place and place.county_name else (f"FIPS {place.fips}" if place else "")),
                       ("Census tract", place.tract if place else ""),
                       ("Found by", {"address": "the address you gave (Census geocoder)", "county code": "the county code you gave"}.get(place.how, "") if place else ""),
                       ("Public data pulled on", mk.fetched + (f" (saved copies on this machine used for: {', '.join(mk.cached)})" if mk.cached else ""))):
            if v:
                ws.cell(row=r, column=1, value=lab)
                book.value(ws, r, 2, v)
                r += 1
        r += 1

    if mk.facts:
        _header_row(ws, r, HEAD, {1, 3, 4, 5, 6, 7})
        r += 1
        for sec in SECTIONS:
            facts = [f for f in mk.facts if f.section == sec]
            if not facts:
                continue
            section(sec)
            for f in facts:
                lab = _label(f)
                ws.cell(row=r, column=1, value=lab)
                if f.value is not None:
                    book.value(ws, r, 2, f.value, f.fmt)
                else:
                    ws.cell(row=r, column=2, value="not published").font = _font(GREY, italic=True)
                for col, v in ((3, f.geography), (4, f.vintage), (5, f.source), (6, f.note), (7, f.url)):
                    ws.cell(row=r, column=col, value=v).font = _font(GREY) if col > 4 else _font()
                row_of[f.key], val[f.key] = r, f.value if isinstance(f.value, (int, float)) else None
                r += 1
            _computed_rows(sec, mk, row_of, val, computed, ctx)
        r += 1

    if mk.facts and ctx.report.rent_roll and ctx.mix_total_row:
        r = _rent_compare(book, ws, r, ctx, mk, row_of, val)

    file = getattr(mk, "file", None)
    file_cells: dict[str, tuple[str, float]] = {}
    if file is not None:
        r = _file_block(book, ws, r, file, file_cells)
    # Rent growth: what the file printed, and the user's own assumption. We never forecast it.
    section("Rent growth (we don't forecast it)")
    if "growth" in file_cells:
        ref, v = file_cells["growth"]
        ws.cell(row=r, column=1, value=KEY["file_growth"] + f" history period ({file_cells['growth_period'][0]})")
        book.formula(ws, r, 2, ref, v, "0.0%")
        ws.cell(row=r, column=6, value="As printed in your file (its own definition and period)").font = _font(GREY, italic=True)
        r += 1
    else:
        ws.cell(row=r, column=1, value="Rent growth from a market file")
        ws.cell(row=r, column=2, value="none given").font = _font(GREY, italic=True)
        ws.cell(row=r, column=6, value="Add your market export (oyu --market-file) to show the rent growth it prints").font = _font(GREY, italic=True)
        r += 1
    if ctx.report.t12:
        ref = f"{q(PF_SHEET)}!$B$6"
        ws.cell(row=r, column=1, value="Your income growth assumption (Pro Forma B6)")
        book.formula(ws, r, 2, f'IF({ref}="","",{ref})', "", "0.00%")
        ws.cell(row=r, column=6, value="Your typed assumption; blank = flat. Compare it with the market file above").font = _font(GREY, italic=True)
        r += 1
    r += 1

    if mk.missing:
        section("What's missing and why")
        for what, why in mk.missing:
            ws.cell(row=r, column=1, value=what)
            ws.cell(row=r, column=2, value=why).font = _font(GREY, italic=True)
            r += 1
        r += 1
    if mk.facts or mk.missing:
        section("Notices")
        ws.cell(row=r, column=1, value="Public data is free government data, not a paid market report: no rent comps, no deal pipeline, no forecasts. "
                "Only the address or county code left this machine to fetch it.").font = _font(GREY, italic=True)
        r += 1
        for n in NOTICES:
            ws.cell(row=r, column=1, value=n).font = _font(GREY, italic=True)
            r += 1
        ws.cell(row=r, column=1, value=f"Data retrieved on {mk.fetched} (or the saved-copy date shown above).").font = _font(GREY, italic=True)
    _widths(ws, [52, 16, 30, 26, 46, 56, 60])
    _print_setup(ws)


def _section(ws, r: int, title: str) -> int:
    """A shaded section heading on row r; returns the next row."""
    c = ws.cell(row=r, column=1, value=title)
    c.font, c.fill = _font(NAVY, True), SECTION_FILL
    for col in range(2, len(HEAD) + 1):
        ws.cell(row=r, column=col).fill = SECTION_FILL
    return r + 1


def _ref(row_of: dict, key: str) -> str | None:
    return f"$B${row_of[key]}" if key in row_of else None


def _div(a, b):
    return a / b if a is not None and b else None


def _computed_rows(sec: str, mk: Market, row_of, val, computed, ctx: Ctx) -> None:
    R = lambda k: _ref(row_of, k)  # noqa: E731
    if sec == "People and homes":
        for scope, name in (("county", "county"), ("tract", "census tract")):
            occ, ren, fr, rv = (f"acs.{scope}.{k}" for k in ("occupied", "renters", "for_rent", "rented_vacant"))
            if R(occ) and R(ren) and val.get(occ) is not None and val.get(ren) is not None:
                computed(f"Renter share of occupied homes, {name}", f'IFERROR({R(ren)}/{R(occ)},"")', _div(val[ren], val[occ]), "0.0%",
                         "Renter-occupied / occupied homes (ACS)")
            if all(R(k) for k in (ren, fr, rv)) and None not in (val.get(ren), val.get(fr), val.get(rv)):
                den = val[ren] + val[rv] + val[fr]
                computed(f"Rental vacancy rate, {name}", f'IFERROR({R(fr)}/({R(ren)}+{R(rv)}+{R(fr)}),"")', _div(val[fr], den), "0.0%",
                         "Census definition: vacant for rent / (renter-occupied + rented not occupied + vacant for rent)")
        early = next((f for f in mk.facts if f.key.startswith("acs.county_early.")), None)
        now = next((f for f in mk.facts if f.key.startswith("acs.county.")), None)
        span = f"{early.vintage.split(' ')[0]} to {now.vintage.split(' ')[0]}" if early and now else ""
        for k, lab in (("pop", "Population change, county"), ("households", "Household change, county"),
                       ("income", "Median household income change, county"), ("rent", "Median gross rent change, county")):
            a, b = f"acs.county.{k}", f"acs.county_early.{k}"
            if R(a) and R(b) and val.get(a) is not None and val.get(b):
                computed(lab, f'IFERROR({R(a)}/{R(b)}-1,"")', val[a] / val[b] - 1, "0.0%",
                         "Latest 5-year estimate / the one five years earlier - 1 (two non-overlapping 5-year windows; history, not a forecast)",
                         when=span)
    elif sec == "Jobs":
        a, b = "bls.05.latest", "bls.05.year_ago"
        if R(a) and R(b) and val.get(a) is not None and val.get(b):
            computed(KEY["jobs_chg"], f'IFERROR({R(a)}/{R(b)}-1,"")', val[a] / val[b] - 1, "0.0%",
                     "Employed residents, latest month / same month a year earlier - 1")
        a, b = "bls.03.latest", "bls.03.year_ago"
        if R(a) and R(b) and val.get(a) is not None and val.get(b) is not None:
            computed("Unemployment rate change over the year (points)", f'IFERROR({R(a)}-{R(b)},"")', val[a] - val[b], "0.0%",
                     "Latest month minus the same month a year earlier")
    elif sec == "New supply":
        keys = [f.key for f in mk.facts if f.key.startswith("bps.") and f.key.endswith(".5plus") and f.key in row_of]
        if keys:
            years = sorted(k.split(".")[1] for k in keys)
            n = len(keys)
            total = sum(val.get(k) or 0 for k in keys)
            cells = ",".join(R(k) for k in keys)
            tot_row = "$B$%d" % computed(f"{KEY['permits_5']} {n} years ({years[0]}-{years[-1]})", f"SUM({cells})", total, "#,##0",
                                         "Sum of the yearly 5+ unit rows above", when=f"{years[0]}-{years[-1]}")
            hh = "acs.county.households"
            if R(hh) and val.get(hh):
                computed(f"{KEY['permits_per_hh']} (last {n} years)", f'IFERROR({tot_row}/{R(hh)}*1000,"")', total / val[hh] * 1000, "0.0",
                         "5+ unit homes permitted over those years / county households (ACS) x 1,000")
    elif sec == "Rates" and ctx.report.t12 and R("fred.DGS10"):
        ref = f"{q(UW_SHEET)}!$B$8"
        computed("Your interest rate input (Quick Underwrite B8)", f'IF({ref}="","",{ref})', "", "0.000%", "Your typed rate; blank = not typed")
        computed("Your rate over the 10-year Treasury", f'IF(N({ref})=0,"",{ref}-{R("fred.DGS10")})', "", "0.000%",
                 "Your rate minus the latest 10-year Treasury above (a spread check, not a quote)")



COMPARE_TITLE = "Your rent roll vs public rent figures (context, not comps)"
COMPARE_HEAD = ["Bedrooms", "Occupied units", "Your avg in-place rent", "Public figure", "Public rent ($ per month)",
                "Your rent minus public", "Your rent vs public"]
COMPARE_NOTE = (
    "Your rents are contract rents from the rent roll (Unit Mix tab). HUD Fair Market Rents and the Census median are gross rents "
    "(rent plus utilities the tenant pays), so a rent roll that excludes utilities will usually look lower. HUD's figure is the 40th "
    "percentile for recent movers across the whole FMR area; the Census median covers every rented home of every size, houses "
    "included, over five years of surveys. Nothing here is adjusted or estimated: a blank says why.")
FMR_OF = {"Studio": ("fmr.studio", "studio"), "1 bed": ("fmr.1", "1 bedroom"), "2 bed": ("fmr.2", "2 bedrooms"),
          "3 bed": ("fmr.3", "3 bedrooms"), "4+ bed": ("fmr.4", "4 bedrooms")}


def _rent_compare(book: Book, ws, r: int, ctx: Ctx, mk: Market, row_of: dict, val: dict) -> int:
    """Average in-place rent (occupied units) from the Unit Mix tab next to HUD's Fair Market Rent for the same bedroom
    count, and the all-units average next to the Census median gross rent. Live links and formulas; a public figure
    that wasn't pulled, or a bedroom count the rent roll doesn't show, stays blank with the reason."""
    if mk.place is None:  # no public data was asked for (a market file alone)
        return r
    mix = q("Unit Mix")
    r = _section(ws, r, COMPARE_TITLE)
    ws.cell(row=r, column=1, value=COMPARE_NOTE).font = _font(GREY, italic=True)
    r += 1
    _header_row(ws, r, COMPARE_HEAD, {1, 4})
    r += 1

    def line(label: str, units_ref: str, units, rent_ref: str, rent, public: str, key: str | None, why: str = "") -> None:
        nonlocal r
        book.value(ws, r, 1, label, color=BLACK)
        book.formula(ws, r, 2, units_ref, units if units is not None else "", COUNT)
        book.formula(ws, r, 3, f'IF({rent_ref}="","",{rent_ref})', rent if rent is not None else "", MONEY)
        pv = val.get(key) if key else None
        if key and key in row_of and pv is not None:
            ws.cell(row=r, column=4, value=public)
            book.formula(ws, r, 5, f"$B${row_of[key]}", pv, MONEY)
        else:
            ws.cell(row=r, column=4, value=why).font = _font(GREY, italic=True)
            pv = None
        ok = rent not in (None, "") and pv
        book.formula(ws, r, 6, f'IF(OR(C{r}="",E{r}=""),"",C{r}-E{r})', rent - pv if ok else "", MONEY)
        book.formula(ws, r, 7, f'IF(OR(C{r}="",N(E{r})=0),"",C{r}/E{r}-1)', rent / pv - 1 if ok else "", PCT_DIFF)
        r += 1

    fmr_missing = "HUD Fair Market Rent not pulled (see What's missing and why)"
    rr = ctx.report.rent_roll
    for label, (row, b) in ctx.bed_cells.items():
        units, rent = (f"{mix}!$D${row}", b["Occupied"]), (f"{mix}!$H${row}", b["Avg in-place rent (occupied)"])
        if label == "Not shown":
            line(label, *units, *rent, "", None, "None: the rent roll doesn't show a bedroom count for these units")
            continue
        key, beds = FMR_OF[label]
        f = mk.get(key)
        public = f"HUD Fair Market Rent, {beds} ({f.vintage}, {f.geography})" if f else ""
        if label == "4+ bed" and any(u.beds and u.beds > 4 for u in rr.units):
            public += "; your group includes units with more than 4 bedrooms"
        why = fmr_missing if f is None else f"HUD published no {beds} figure for this area"
        line(label, *units, *rent, public, key, why)
    t = ctx.mix_total_row
    rrm = {m.name: m.value for m in rr.result.metrics}
    total = (f"{mix}!$C${t}", rrm.get("Occupied units"), f"{mix}!$G${t}", rrm.get("Average in-place rent (occupied)"))
    for scope, name in (("county", "county"), ("tract", "census tract")):
        key = f"acs.{scope}.rent"
        f = mk.get(key)
        if f is None and scope == "tract":
            continue
        public = f"Census median gross rent, {name} ({f.geography}, {f.vintage})" if f else ""
        why = ("Census median gross rent not pulled (see What's missing and why)" if f is None
               else f"the ACS {f.vintage} shows no median gross rent for this {name}")
        line("All units", *total, public, key, why)
    if not ctx.bed_cells:
        ws.cell(row=r, column=1, value="HUD rents by bedroom count aren't lined up: the rent roll doesn't show bedrooms "
                "(no beds column, and the floorplan names don't say).").font = _font(GREY, italic=True)
        r += 1
    return r + 1


def _file_block(book: Book, ws, r: int, file, cells: dict) -> int:
    geo = f" for {file.geography[0]}" if file.geography else ""
    r = _section(ws, r, f"Your market file: {file.name}{geo}")
    ws.cell(row=r, column=1, value="As printed in your file (blue). Forecast rows are the file's own forecast, labeled as such; we add none.").font = _font(GREY, italic=True)
    r += 1
    from .market_file import FMT, LABEL

    fields = file.fields
    _header_row(ws, r, ["Period", "History or forecast"] + [LABEL[f] for f in fields] + ["Where in your file"], {1, 2, 3 + len(fields)})
    r += 1
    first = r
    last_hist: dict[str, tuple[int, int, float]] = {}  # field -> (sheet row, index in file rows, value)
    col_of = {f: 3 + i for i, f in enumerate(fields)}
    for i, row in enumerate(file.rows):
        book.value(ws, r, 1, row.period)
        ws.cell(row=r, column=2, value="Forecast (your file)" if row.forecast else "History").font = _font(GREY, italic=row.forecast)
        for f, (v, _ref) in row.values.items():
            book.value(ws, r, col_of[f], v, FMT[f])
            if not row.forecast:
                last_hist[f] = (r, i, v)
        ws.cell(row=r, column=3 + len(fields), value=f"row of {row.period_ref}" if row.period_ref else "").font = _font(GREY)
        r += 1
    r += 1
    from openpyxl.utils import get_column_letter as L

    for f, key in (("asking_rent", "file_rent"), ("effective_rent", "file_eff_rent"), ("vacancy", "file_vac"), ("occupancy", "file_occ"),
                   ("under_construction", "file_uc")):
        if f in last_hist:
            row, i, v = last_hist[f]
            ws.cell(row=r, column=1, value=f"{KEY[key]} ({file.rows[i].period})")
            book.formula(ws, r, 2, f"${L(col_of[f])}${row}", v, FMT[f])
            r += 1
    # Asking rent change over the last year, from the file's own history: same period label one year earlier.
    if "asking_rent" in last_hist:
        row, i, v = last_hist["asking_rent"]
        prior = _year_earlier(file, i, "asking_rent")
        if prior is not None:
            pr = first + prior
            pv = file.rows[prior].values["asking_rent"][0]
            ws.cell(row=r, column=1, value=f"Asking rent change over the year in your file ({file.rows[prior].period} to {file.rows[i].period})")
            c = L(col_of["asking_rent"])
            book.formula(ws, r, 2, f'IFERROR(${c}${row}/${c}${pr}-1,"")', v / pv - 1 if pv else "", "0.0%")
            ws.cell(row=r, column=6, value="Computed from two history rows of your file (not a forecast)").font = _font(GREY, italic=True)
            r += 1
    for f in ("rent_growth", "eff_rent_growth"):
        if f in last_hist and "growth" not in cells:
            row, i, v = last_hist[f]
            cells["growth"] = (f"${L(col_of[f])}${row}", v)
            cells["growth_period"] = (file.rows[i].period, "")
    return r + 1


def _year_earlier(file, i: int, f: str) -> int | None:
    p = file.rows[i].period
    m = re.search(r"(19|20)\d\d", p)
    if not m:
        return None
    want = p[:m.start()] + str(int(m.group(0)) - 1) + p[m.end():]
    for j, row in enumerate(file.rows):
        if j != i and row.period == want and f in row.values and not row.forecast:
            return j
    return None
