"""The "Monthly Cash Flow" tab: the Pro Forma's ten years, month by month, with live formulas.

Each year is spread over its 12 months: rent and most costs evenly, loss-to-lease lease by lease when the app worked it
out that way, renovation premiums as units finish, the management fee with income. A refinance and the sale land in
the last month of their year. The block near the top proves every 12 months add back up to the Pro Forma's year. Same
math as `monthly()` and `months_at()` in oyu/forecast.py; change both together.
"""

from __future__ import annotations

from typing import Any, Callable

from .workbook import (
    BLUE,
    CALLED,
    CP_CASH,
    CP_EQ,
    CP_SET,
    DB,
    GREY,
    HOLD,
    INPUT_FILL,
    MAX_HOLD,
    MC_SHEET,
    MONEY,
    NAVY,
    NOI_BORDER,
    OB_EXP_HEAD,
    OB_OTHER,
    OB_PCT_IN,
    OB_REV,
    OB_SHEET,
    OB_UNMAPPED,
    PCT,
    PF_SHEET,
    PF_TEN,
    RH,
    SET_ASIDE,
    SU,
    TOTAL_BORDER,
    CATEGORY_NAMES,
    Book,
    Ctx,
    _font,
    _header_row,
    _on,
    _os_rows,
    _print_setup,
    _title_block,
    _widths,
    get_column_letter,
    q,
)

MONTHS = 12 * MAX_HOLD
M_COL = [get_column_letter(3 + i) for i in range(MONTHS)]  # C.. = months 1-120; B = closing
M_LAST = M_COL[-1]
TIE = 17  # header of the 12-months-add-up check
LTL_IN = TIE + 7  # yellow row: loss-to-lease % by month
HEAD = LTL_IN + 2  # header of the monthly table
FIRST = HEAD + 1
LINES = 45  # rows kept for the table, so the rows below it don't move with the number of expense lines
MATH = FIRST + LINES + 1
MONTH_ROW = {k: MATH + 1 + i for i, k in enumerate(("x", "a", "b", "c", "ua", "offer", "offer_un"))}


def monthly_tab(book: Book, ctx: Ctx) -> None:
    from .offer_tab import A_LOAN, A_OFFER, M_A, M_B, M_C, M_DS, M_EQ, M_FDS, M_K, M_R, M_S, M_SET, M_UA, M_X, OFFER_SHEET

    ws = book.sheet(MC_SHEET, grid=False)
    _title_block(book, ws, ctx, "Monthly cash flow (the Pro Forma, month by month)", 12)
    p, b, o = f"{q(PF_SHEET)}!", f"{q(OB_SHEET)}!", f"{q(OFFER_SHEET)}!"
    H = f"{p}{HOLD}"
    noi0 = ctx.os_vals["income"][0] - ctx.os_vals["expense"][0]
    exp_keys = _os_rows(ctx.report.t12)[1]
    val = lambda k: float(ctx.os_vals.get(k, (0.0, 0.0))[0] or 0.0)  # noqa: E731
    grey = lambda r, col, text: setattr(ws.cell(row=r, column=col, value=text), "font", _font(GREY, italic=True))  # noqa: E731
    ws.cell(row=5, column=1, value="Price, loan and every input come from the other tabs. The only yellow cells here are loss-to-lease by month.").font = _font(GREY, italic=True)

    # ---- the monthly table: rows are added in reading order, and later rows point back at earlier ones by name
    R: dict[str, int] = {}
    r = FIRST

    def line(key: str, label: str, f: Callable[[int, str, str], str], stored: Callable[[int], Any], fmt: str = MONEY, bold: bool = False, b0=None, border=None) -> None:
        """f(month 1-120, this column, that year's column on the yearly tabs) -> formula. b0 = (formula, stored) at closing."""
        nonlocal r
        R[key] = r
        ws.cell(row=r, column=1, value=label).font = _font(bold=bold)
        if b0 is not None:
            book.formula(ws, r, 2, b0[0], b0[1], fmt, bold=bold)
        for i, c in enumerate(M_COL):
            book.formula(ws, r, 3 + i, f(i + 1, c, PF_TEN[i // 12]), stored(i + 1), fmt, bold=bold)
        if border is not None:
            for col in range(1, 3 + MONTHS):
                ws.cell(row=r, column=col).border = border
        r += 1

    held = lambda m: m <= 60  # noqa: E731  stored results are for blank inputs: a 5-year hold, flat growth
    yr = lambda m: (m - 1) // 12 + 1  # noqa: E731
    moy = lambda m: (m - 1) % 12 + 1  # noqa: E731
    prev = lambda m: M_COL[m - 2] if m > 1 else "B"  # noqa: E731
    ws.cell(row=LTL_IN - 1, column=1, value="Loss-to-lease by month").font = _font(NAVY, True)
    ws.cell(row=LTL_IN, column=1, value="Share of that month's gross potential rent")
    grey(LTL_IN - 1, 2, "Blank = the year's share. The app fills this in when loss-to-lease is worked out lease by lease; it has to average to the year's share on Operating Build, or the check above fails")
    for c in M_COL:
        cell = ws[f"{c}{LTL_IN}"]
        cell.fill, cell.number_format, cell.font = INPUT_FILL, '0.0%', _font(BLUE)
    _header_row(ws, HEAD, ["At the price typed on Quick Underwrite", "Closing"] + [f"Month {m}" for m in range(1, MONTHS + 1)], {1})
    R["year"] = r
    ws.cell(row=r, column=1, value="Year")
    for i in range(MONTHS):
        book.value(ws, r, 3 + i, i // 12 + 1, "0", color=GREY)
    r += 1

    rev = {"gpr": OB_REV, **{k: OB_REV + 1 + i for i, k in enumerate(OB_PCT_IN)}, "other_income": OB_OTHER, "unmapped_income": OB_UNMAPPED}
    present = [k for k in rev if k == "gpr" or ctx.os_vals.get(k) is not None or k in OB_PCT_IN]
    first_income = r
    for k in present:
        row = rev[k]
        if k == "loss_to_lease":
            line(k, CATEGORY_NAMES[k], lambda m, c, y, row=row: f'IF({c}${LTL_IN}="",{b}{y}{row}/12,-{c}${LTL_IN}*{b}{y}{OB_REV}/12)', lambda m, k=k: val(k) / 12)
        else:
            line(k, CATEGORY_NAMES[k], lambda m, c, y, row=row: f"{b}{y}{row}/12", lambda m, k=k: val(k) / 12)

    def premium(m: int, c: str, y: str) -> str:
        n = get_column_letter(1 + yr(m))  # Pro Forma column holding that year's units renovated
        before = f"{PF_TEN[yr(m) - 2]}{RH + 5}" if yr(m) > 1 else ""
        return f"N({p}$B${RH + 3})*({f'{p}{before}' if before else '0'}+N({p}{n}{RH + 1})*MAX(0,MIN(1,{moy(m) - 12}+MIN(12,N({p}$B${RH + 4})))))"

    line("reno", "Renovation premiums", premium, lambda m: 0.0)
    line("income", "Total income", lambda m, c, y: f"SUM({c}{first_income}:{c}{r - 1})", lambda m: val("income") / 12, bold=True, border=TOTAL_BORDER)
    first_exp = r
    for j, k in enumerate(exp_keys):
        row = OB_EXP_HEAD + 1 + j
        if k == "management_fee":  # follows income
            line(k, CATEGORY_NAMES[k], lambda m, c, y, row=row: f"IF({p}{y}14=0,{b}{y}{row}/12,{b}{y}{row}*{c}{R['income']}/{p}{y}14)", lambda m, k=k: val(k) / 12)
        else:
            line(k, CATEGORY_NAMES[k], lambda m, c, y, row=row: f"{b}{y}{row}/12", lambda m, k=k: val(k) / 12)
    line("expense", "Total expenses", lambda m, c, y: f"SUM({c}{first_exp}:{c}{r - 1})", lambda m: val("expense") / 12, bold=True, border=TOTAL_BORDER)
    line("noi", "Net operating income", lambda m, c, y: f"{c}{R['income']}-{c}{R['expense']}", lambda m: noi0 / 12, bold=True, border=NOI_BORDER)
    line("reserves", "Replacement reserves", lambda m, c, y: f"{p}{y}17/12", lambda m: 0.0)
    line("cash", "Capital spending paid from cash flow", lambda m, c, y: f"{p}{y}{CP_CASH}/12", lambda m: 0.0)
    line("ds", "Debt service", lambda m, c, y: f"IF({c}{R['year']}>{H},0,{p}{y}20/12)", lambda m: 0.0)
    line("after", "Cash paid out after debt service (negative = falls short)", lambda m, c, y: f"IF({c}{R['year']}>{H},0,{c}{R['noi']}-{c}{R['reserves']}-{c}{R['cash']}-{c}{R['ds']})",
         lambda m: noi0 / 12 if held(m) else 0.0, bold=True, border=TOTAL_BORDER)
    line("eq", "Capital spending paid with new equity", lambda m, c, y: f"{p}{y}{CP_EQ}/12", lambda m: 0.0)
    line("refi", "Net refinance proceeds", lambda m, c, y: f"IF({c}{R['year']}>{H},0,{p}{y}{DB + 22})" if moy(m) == 12 else "0", lambda m: 0.0)
    line("sale", "Net sale proceeds", lambda m, c, y: f"IF({c}{R['year']}={H},N({p}$B$27),0)" if moy(m) == 12 else "0", lambda m: 0.0)
    line("lev", "Levered cash flow", lambda m, c, y: f"{c}{R['after']}-{c}{R['eq']}+{c}{R['refi']}+{c}{R['sale']}", lambda m: noi0 / 12 if held(m) else 0.0, bold=True,
         b0=(f'IF({p}$B$31="","",{p}$B$31)', ""), border=NOI_BORDER)
    gross = f"IF({p}$B$24=\"\",0,{p}$B$24+{p}$B$25)"
    line("unlev", "Unlevered cash flow", lambda m, c, y: f"IF({c}{R['year']}>{H},0,{c}{R['noi']}-{c}{R['reserves']}-{c}{R['cash']}-{c}{R['eq']}"
         + (f"+IF({c}{R['year']}={H},{gross},0))" if moy(m) == 12 else ")"), lambda m: noi0 / 12 if held(m) else 0.0, b0=(f'IF({p}$B$30="","",{p}$B$30)', ""))
    line("begin", "Loan balance, start of month", lambda m, c, y: f"IF({c}{R['year']}>{H},0,{f'{p}{y}{DB + 14}' if moy(m) == 1 else f'{prev(m)}{r + 1}'})", lambda m: 0.0)
    line("end", "Loan balance, end of month (before a payoff)", lambda m, c, y: f"{c}{R['begin']}*(1+{p}{y}{DB + 13}/12)-{c}{R['ds']}", lambda m: 0.0)
    line("held", "Set aside for capital spending, not yet spent", lambda m, c, y: f"{prev(m)}{r}-{p}{y}{CP_SET}/12", lambda m: 0.0, b0=(_on(p, SET_ASIDE), 0.0))
    line("cum", "Equity in, net of cash back (negative = still in the deal)", lambda m, c, y: f'IF({prev(m)}{r}="","",{prev(m)}{r}+{c}{R["lev"]})', lambda m: "",
         b0=(f'IF(B{R["lev"]}="","",B{R["lev"]})', ""))
    line("short", "Cash flow falls short by", lambda m, c, y: f"IF({c}{R['after']}<-0.005,-{c}{R['after']},0)", lambda m: 0.0)
    line("flag", "Short this month (1 = yes)", lambda m, c, y: f"IF({c}{R['short']}>0,1,0)", lambda m: 0.0, fmt="0")
    assert r <= FIRST + LINES, "the monthly table outgrew its rows: raise LINES"
    row = lambda k, from_b=False: f"{'B' if from_b else 'C'}{R[k]}:{M_LAST}{R[k]}"  # noqa: E731

    # ---- behind the offer: the same months as lines in the price and the loan
    ws.cell(row=MATH, column=1, value="Behind the Offer Price tab: each month as a + b x price + c x loan (no inputs below this line)").font = _font(NAVY, True)
    labels = {"x": "NOI before taxes that move with the price", "a": "Levered: fixed part (a)", "b": "Levered: per $1 of price (b)", "c": "Levered: per $1 of loan (c)",
              "ua": "Unlevered: fixed part", "offer": "Levered cash flow at the offer", "offer_un": "Unlevered cash flow at the offer"}
    for k, label in labels.items():
        ws.cell(row=MONTH_ROW[k], column=1, value=label).font = _font()
    small = '0.000000_);(0.000000);"-"_)'
    tax = R["taxes"]
    off, ln = f"{o}$B${A_OFFER}", f"{o}$B${A_LOAN}"
    for k, m_ in (("a", M_A), ("b", M_B), ("c", M_C), ("ua", M_UA)):
        book.formula(ws, MONTH_ROW[k], 2, f"{o}$B${m_}", {"b": -1.0, "c": 1.0}.get(k, 0.0), small if k in "bc" else MONEY)
    for i, c in enumerate(["B", *M_COL]):
        book.formula(ws, MONTH_ROW["offer"], 2 + i, f'IF({off}="","",{c}{MONTH_ROW["a"]}+{c}{MONTH_ROW["b"]}*{off}+{c}{MONTH_ROW["c"]}*{ln})', "", MONEY)
        book.formula(ws, MONTH_ROW["offer_un"], 2 + i, f'IF({off}="","",{c}{MONTH_ROW["ua"]}+{c}{MONTH_ROW["b"]}*{off})', "", MONEY)
        if not i:
            continue
        y, last, live = PF_TEN[(i - 1) // 12], moy(i) == 12, noi0 / 12 if held(i) else 0.0
        out = f"{c}{R['year']}>{H}"
        run = f"{o}{y}{M_R}-{o}{y}{M_K}+{o}{y}{M_SET}"
        book.formula(ws, MONTH_ROW["x"], 2 + i, f"{c}{R['noi']}+IF({o}$C${M_S}>0,{c}{tax},0)", noi0 / 12, MONEY)
        x = f"{c}{MONTH_ROW['x']}"
        # A year's a, b and c less its running part is the refinance and the sale: that lands in month 12.
        ends = {"a": f"+{o}{y}{M_A}-({o}{y}{M_X}-{run}-{o}{y}{M_FDS})", "ua": f"+{o}{y}{M_UA}-({o}{y}{M_X}-{run})", "b": f"+{o}{y}{M_B}+{o}{y}{M_S}", "c": f"+{o}{y}{M_C}+{o}{y}{M_DS}"}
        f = {"a": f"{x}-({o}{y}{M_R}+{o}{y}{M_K}-{o}{y}{M_SET}+{o}{y}{M_FDS})/12", "ua": f"{x}-({o}{y}{M_R}+{o}{y}{M_K}-{o}{y}{M_SET})/12",
             "b": f"-{o}{y}{M_S}/12", "c": f"-{o}{y}{M_DS}/12"}
        for k in f:
            book.formula(ws, MONTH_ROW[k], 2 + i, f"IF({out},0,{f[k]}{ends[k] if last else ''})", live if k in ("a", "ua") else 0.0, small if k in "bc" else MONEY)

    # ---- returns, monthly next to yearly
    irr = lambda rng: f"IFERROR((1+IRR({rng},0.01))^12-1,\"\")"  # noqa: E731
    at_offer = lambda k: f"$B${MONTH_ROW[k]}:${M_LAST}${MONTH_ROW[k]}"  # noqa: E731
    _header_row(ws, 6, ["Monthly next to yearly", "Monthly", "Yearly", "", "", ""], {1})
    gave = f'IF({off}="","",IF(N({p}$B$8)<=0,"",'
    rows: list[tuple[int, str, str, str | None, str, str]] = [
        (7, "Levered IRR", f'IF(OR({p}$B$33="",B{R["lev"]}=""),"",{irr(row("lev", True))})', f'IF({p}$B$33="","",{p}$B$33)', PCT,
         "Monthly = the monthly IRR compounded over 12 months. Cash that comes in through the year counts sooner, so it's usually higher than the yearly figure"),
        (8, "Unlevered IRR", f'IF(OR({p}$B$32="",B{R["unlev"]}=""),"",{irr(row("unlev", True))})', f'IF({p}$B$32="","",{p}$B$32)', PCT, ""),
        (9, "Equity put in at closing", f'IF({p}$B${SU + 17}="","",{p}$B${SU + 17})', None, MONEY, "Includes any capital spending set aside at closing"),
        (10, "New equity put in later for capital spending", _on(p, CALLED), None, MONEY, "Pro Forma, capital spending block"),
        (11, "Most equity in the deal at any one time", f'IF(B{R["cum"]}="","",-MIN(B{R["cum"]}:{M_LAST}{R["cum"]}))', None, MONEY, "Everything put in so far, less everything paid out so far, at its peak"),
        (12, "Months cash flow falls short", f"SUM({row('flag')})", None, "0", "Cash flow doesn't cover debt service, reserves and the capital spending it pays for. Somebody has to fund these months"),
        (13, "Cash short in those months, total", f"SUM({row('short')})", None, MONEY, ""),
        (14, "Levered IRR at the offer", f'{gave}{irr(at_offer("offer"))}))', None, PCT, "At the price on the Offer Price tab"),
        (15, "Unlevered IRR at the offer", f'{gave}{irr(at_offer("offer_un"))}))', None, PCT, ""),
    ]
    for rr, label, f, yearly, fmt, how in rows:
        ws.cell(row=rr, column=1, value=label).font = _font(bold=rr in (7, 8))
        book.formula(ws, rr, 2, f, 0.0 if rr in (10, 12, 13) else "", fmt, bold=rr in (7, 8))
        if yearly:
            book.formula(ws, rr, 3, yearly, "", fmt)
        grey(rr, 4, how)

    # ---- every 12 months against the year
    _header_row(ws, TIE, ["Do 12 months add up to the year?"] + [f"Year {y}" for y in range(1, MAX_HOLD + 1)], {1})
    for rr, label, k, yr_row in ((TIE + 1, "Net operating income: months less year", "noi", 16), (TIE + 2, "Levered cash flow: months less year", "lev", 31)):
        ws.cell(row=rr, column=1, value=label)
        for i, y in enumerate(PF_TEN):
            book.formula(ws, rr, 2 + i, f"ROUND(SUM({M_COL[12 * i]}{R[k]}:{M_COL[12 * i + 11]}{R[k]})-{p}{y}{yr_row},2)", 0.0, '#,##0.00;-#,##0.00;0')
    ws.cell(row=TIE + 3, column=1, value="Check").font = _font(bold=True)
    end = get_column_letter(1 + MAX_HOLD)
    book.formula(ws, TIE + 3, 2, f'IF(AND(MAX(B{TIE + 1}:{end}{TIE + 2})<1,MIN(B{TIE + 1}:{end}{TIE + 2})>-1),"OK","DOES NOT TIE")', "OK", "General", bold=True)
    ws.freeze_panes = "B4"
    _widths(ws, [58, 16] + [13] * MONTHS)
    _print_setup(ws)
