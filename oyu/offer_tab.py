"""The "Offer Price" tab: type your return targets, read the most you can pay.

Live formulas, no Goal Seek and no circular references. Each year's levered cash flow is a straight line in the price
and the loan (a + b x price + c x loan), and so is each lender limit, so every target turns into A + B x price + C x loan
= 0 and the price is worked out exactly. The block at the bottom puts the offer back through the cash flows and shows
the return it gets, so the answer proves itself. Same math as oyu/forecast.py; change both together.
"""

from __future__ import annotations

from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from .forecast import TARGETS
from .workbook import (
    BLUE,
    CP_EQ,
    CP_SET,
    DB,
    GREY,
    HOLD,
    INPUT_FILL,
    MC_SHEET,
    MAX_HOLD,
    MONEY,
    NAVY,
    NOI_BORDER,
    OB_EXP_HEAD,
    OB_SHEET,
    OS_SHEET,
    PCT,
    PF_SHEET,
    PF_TEN,
    PF_YEARS,
    SN_STEPS,
    SU,
    UW_SHEET,
    Book,
    Ctx,
    _font,
    _header_row,
    _os_rows,
    _print_setup,
    _title_block,
    _widths,
    get_column_letter,
    q,
)

OFFER_SHEET = "Offer Price"
MULT = '0.00"x"'
TG = 6  # header of the targets table; one row per target follows, in TARGETS order
T_ROW = {k: TG + 1 + i for i, k in enumerate(TARGETS)}
YOC_YEAR = TG + 1 + len(TARGETS)  # the year yield on cost is measured in
BASIS = YOC_YEAR + 1  # what the IRR targets are measured on: Yearly (blank) or Monthly
AN = YOC_YEAR + 2  # the answer block
A_OFFER, A_BIND, A_ROUND, A_UNIT, A_LOAN, A_LIMIT, A_EQUITY, A_PRICE, A_ROOM, A_ASK, A_ASKROOM = (AN + 1 + i for i in range(11))
PR = AN + 14  # the proof: cash flows at the offer
P_FLOW, P_UNLEV, P_CASH, P_NOI = PR + 1, PR + 2, PR + 3, PR + 4
PO = PR + 6  # returns at the offer
GRD = PO + 11  # offer by target IRR x exit cap
MA = GRD + 13  # the math: yearly lines
M_X, M_S, M_R, M_K, M_BAL, M_DS, M_END, M_FDS, M_FEND, M_A, M_B, M_C, M_UA, M_SET, M_EQ = (MA + 2 + i for i in range(15))
LM = MA + 19  # lender limits as lines in the price
L_LTV, L_DSCR, L_DY, L_LOAN = (LM + 1 + i for i in range(4))
SO = LM + 7  # each target's line and the price under each limit
GF = SO + 12  # the 25 rows behind the grid


def offer_tab(book: Book, ctx: Ctx) -> None:
    ws = book.sheet(OFFER_SHEET, grid=False)
    _title_block(book, ws, ctx, "Offer price (type your return targets, read the most you can pay)", 13)
    u, p, b, o = f"{q(UW_SHEET)}!", f"{q(PF_SHEET)}!", f"{q(OB_SHEET)}!", f"{q(OS_SHEET)}!"
    units = ctx.summary_cell.get("Total units")
    _, exp_keys = _os_rows(ctx.report.t12)
    tax = OB_EXP_HEAD + 1 + exp_keys.index("taxes")  # Operating Build row
    tax12 = f"{o}${ctx.os_t12_col}${ctx.os_row['taxes']}"
    L = PF_TEN[-1]
    H = f"{p}{HOLD}"
    inp = lambda r, col=2, fmt=PCT: _input(ws, r, col, fmt)  # noqa: E731
    grey = lambda r, col, text: setattr(ws.cell(row=r, column=col, value=text), "font", _font(GREY, italic=True))  # noqa: E731

    # ---- targets
    ws.cell(row=5, column=1, value="Your return targets (yellow cells; blank = not a target). The offer has to hit every one you type.").font = _font(NAVY, True)
    _header_row(ws, TG, ["Return target", "At least", "Most you can pay", "Loan at that price", "Loan set by", "How it's measured"], {1, 5, 6})
    for i, (k, (label, how, kind)) in enumerate(TARGETS.items()):
        r, s = T_ROW[k], SO + 1 + i
        ws.cell(row=r, column=1, value=label)
        inp(r, 2, MULT if kind == "x" else '0.00%')
        needs_exit = k in ("t_lev_irr", "t_em", "t_unlev_irr")
        needs_rate = k in ("t_lev_irr", "t_em", "t_coc1", "t_avg_coc")
        why = f'IF(N({p}$B$8)<=0,"Needs an exit cap rate (Pro Forma B8)",' if needs_exit else "("
        why += f'IF(AND(COUNT($B${L_LTV}:$B${L_LOAN})>0,MIN({p}$C${DB + 13}:INDEX({p}$C${DB + 13}:{L}${DB + 13},{H}))<=0),"Needs an interest rate (Quick Underwrite B8)",' if needs_rate else "("
        price = f'IF($B{r}="","",{why}IF(N($J{s})>0,$J{s},"No price above $0 reaches this target"))))'
        book.formula(ws, r, 3, price, "", MONEY, bold=True)
        book.formula(ws, r, 4, f'IF(N(C{r})=0,"",IF(COUNT($B${L_LTV}:$B${L_LOAN})=0,0,MAX(0,{_loan(f"C{r}")})))', "", MONEY)
        book.formula(ws, r, 5, f'IF(OR(N(C{r})=0,N(D{r})=0),"",{_limit(f"C{r}", f"D{r}")})', "", "General")
        grey(r, 6, how)
    ws.cell(row=YOC_YEAR, column=1, value="Yield on cost: measured in year")
    inp(YOC_YEAR, 2, "0")
    grey(YOC_YEAR, 6, "1 to your hold. Blank = year 1. Used only with a yield-on-cost target")

    ws.cell(row=BASIS, column=1, value="Measure the IRR targets on (Yearly or Monthly)")
    inp(BASIS, 2, "General")
    pick = DataValidation(type="list", formula1='"Yearly,Monthly"', allow_blank=True)
    ws.add_data_validation(pick)
    pick.add(f"B{BASIS}")
    grey(BASIS, 6, "Blank = Yearly. Monthly counts cash in the month it moves (Monthly Cash Flow tab), so the same deal usually shows a higher IRR")
    mo = f'$B${BASIS}="Monthly"'
    mc = f"{q(MC_SHEET)}!"

    # ---- the answer
    first, last = T_ROW["t_lev_irr"], T_ROW["t_yoc"]
    _header_row(ws, AN, ["The most you can offer", "", "", "", "", ""], {1})
    ready = f"AND(COUNT($B${first}:$B${last})>0,COUNT($C${first}:$C${last})=COUNT($B${first}:$B${last}))"
    off = f"$B${A_OFFER}"
    has = f'{off}=""'
    ask = ctx.report.om.facts.get("price") if getattr(ctx.report, "om", None) is not None else None
    rows = [
        (A_OFFER, "Max offer that hits every target", f'IF({ready},MIN($C${first}:$C${last}),"")', MONEY, "The lowest price in the table above. Blank until every target you typed has a price"),
        (A_BIND, "The target that sets it", f'IF({has},"",INDEX($A${first}:$A${last},MATCH({off},$C${first}:$C${last},0)))', "General", "Loosen this one and the offer goes up; the others have room"),
        (A_ROUND, "Rounded down to the nearest $1,000", f'IF({has},"",INT({off}/1000)*1000)', MONEY, "Type this in Quick Underwrite B6 to run the whole model at your offer"),
        (A_UNIT, "Offer per unit", f'IF(OR({has},N({units or 0})=0),"",{off}/{units or 0})', MONEY, "Offer / units on the rent roll"),
        (A_LOAN, "Loan at the offer", f'IF({has},"",IF(COUNT($B${L_LTV}:$B${L_LOAN})=0,0,MAX(0,{_loan(off)})))', MONEY,
         "Your lender's limits (Quick Underwrite rows 40-42) when any is typed, else the loan amount in B7, else no loan"),
        (A_LIMIT, "Loan set by", f'IF(OR({has},N($B${A_LOAN})=0),"",{_limit(off, f"$B${A_LOAN}")})', "General", ""),
        (A_EQUITY, "Equity at the offer", f'IF({has},"",-$B${P_FLOW})', MONEY, "Price, closing and financing costs, and cash spent at closing, less the loan"),
        (A_PRICE, "Your typed price", f'IF(N({u}$B$6)=0,"",{u}$B$6)', MONEY, "Quick Underwrite B6"),
        (A_ROOM, "Offer less your typed price", f'IF(OR({has},$B${A_PRICE}=""),"",{off}-$B${A_PRICE})', '+#,##0;-#,##0;0', "Negative = your price is above what the targets support"),
    ]
    for r, label, f, fmt, how in rows:
        ws.cell(row=r, column=1, value=label).font = _font(bold=r in (A_OFFER, A_BIND))
        book.formula(ws, r, 2, f, "", fmt, bold=r in (A_OFFER, A_BIND))
        grey(r, 6, how)
    for col in (1, 2):
        ws.cell(row=A_OFFER, column=col).border = NOI_BORDER
    ws.cell(row=A_OFFER, column=2).font = _font(bold=True, size=14)
    ws.cell(row=A_ASK, column=1, value="Asking price (offering memo)")
    if ask is not None:
        book.value(ws, A_ASK, 2, ask.value, MONEY)
        grey(A_ASK, 6, f"As printed: {ask.ref}")
    else:
        grey(A_ASK, 6, "No asking price read from an offering memo. You can type one here")
        inp(A_ASK, 2, MONEY)
    ws.cell(row=A_ASKROOM, column=1, value="Offer vs asking price")
    book.formula(ws, A_ASKROOM, 2, f'IF(OR({has},N($B${A_ASK})=0),"",{off}/$B${A_ASK}-1)', "", '+0.0%;-0.0%;0.0%', bold=True)

    # ---- the proof
    ten = ["B", *PF_TEN]
    _header_row(ws, PR, ["Proof: cash flows at the offer", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)], {1})
    ln = f"$B${A_LOAN}"
    for r, label in ((P_FLOW, "Levered cash flow"), (P_UNLEV, "Unlevered cash flow"), (P_CASH, "Cash paid out after debt service (before any refinance or sale)"),
                     (P_NOI, "Net operating income")):
        ws.cell(row=r, column=1, value=label).font = _font(bold=r == P_FLOW)
    for i, c in enumerate(ten):
        book.formula(ws, P_FLOW, 2 + i, f'IF({has},"",{c}{M_A}+{c}{M_B}*{off}+{c}{M_C}*{ln})', "", MONEY, bold=True)
        book.formula(ws, P_UNLEV, 2 + i, f'IF({has},"",{c}{M_UA}+{c}{M_B}*{off})', "", MONEY)
        if i:
            out = f"OR({has},{i}>{H})"
            book.formula(ws, P_CASH, 2 + i, f'IF({out},"",{c}{M_X}-{c}{M_S}*{off}-{c}{M_R}-{c}{M_K}+{c}{M_SET}+{c}{M_EQ}-{c}{M_DS}*{ln}-{c}{M_FDS})', "", MONEY)
            book.formula(ws, P_NOI, 2 + i, f'IF({out},"",{c}{M_X}-{c}{M_S}*{off})', "", MONEY)
    _header_row(ws, PO, ["Returns at the offer", "Gets", "Your target", "Hit?"], {1})
    n = f"MAX(1,MIN({H},IF(N($B${YOC_YEAR})<1,1,INT($B${YOC_YEAR}))))"
    uwnoi = f"($B${LM + 5}-$C${M_S}*{off})"
    irr_at = lambda row, cell: f"IF({mo},{mc}{cell},IRR(B{row}:{L}{row}))"  # noqa: E731
    called = f"SUM($C${M_EQ}:${L}${M_EQ})"
    got = {
        "t_lev_irr": irr_at(P_FLOW, "$B$14"), "t_em": f"(SUM(C{P_FLOW}:{L}{P_FLOW})+{called})/(-B{P_FLOW}+{called})", "t_unlev_irr": irr_at(P_UNLEV, "$B$15"),
        "t_coc1": f"C{P_CASH}/(-B{P_FLOW}+C{M_EQ})", "t_avg_coc": f"SUM(C{P_CASH}:{L}{P_CASH})/{H}/(-B{P_FLOW}+{called})", "t_cap": f"{uwnoi}/{off}",
        "t_yoc": f"INDEX(C{P_NOI}:{L}{P_NOI},{n})/(-B{P_UNLEV}-SUM(C{M_SET}:{L}{M_SET})+SUM(C{M_K}:INDEX(C{M_K}:{L}{M_K},{n})))",
    }
    for i, (k, (label, _, kind)) in enumerate(TARGETS.items()):
        r, fmt = PO + 1 + i, MULT if kind == "x" else '0.00%'
        ws.cell(row=r, column=1, value=label)
        sale = k in ("t_lev_irr", "t_em", "t_unlev_irr")
        cond = f"OR({has},N({p}$B$8)<=0)" if sale else has
        book.formula(ws, r, 2, f'IF({cond},"",IFERROR({got[k]},""))', "", fmt)
        book.formula(ws, r, 3, f'IF($B${T_ROW[k]}="","",$B${T_ROW[k]})', "", fmt)
        book.formula(ws, r, 4, f'IF(OR(B{r}="",C{r}=""),"",IF(B{r}>=C{r}-0.000001,"Yes","No"))', "", "General")
    r = PO + 1 + len(TARGETS)
    for label, f, fmt in (("Loan-to-value", f"{ln}/{off}", PCT),
                          ("DSCR, year 1", f"({uwnoi}-{u}$B$24)/($C${M_DS}*{ln})", MULT)):
        ws.cell(row=r, column=1, value=label)
        book.formula(ws, r, 2, f'IF({has},"",IFERROR({f},""))', "", fmt)
        r += 1

    # ---- offer by target IRR and exit cap
    ws.cell(row=GRD, column=1, value="Most you can pay: levered IRR target (down) x exit cap (across)").font = _font(NAVY, True)
    ws.cell(row=GRD + 1, column=1, value="Step between IRR targets")
    ws.cell(row=GRD + 2, column=1, value="Step between exit caps")
    inp(GRD + 1, 2, '0.00%'), inp(GRD + 2, 2, '0.00%')
    grey(GRD + 1, 3, "Blank = no table. 1.00% shows your target -2% to +2%. This table looks at the levered IRR alone, not your other targets")
    grey(GRD + 2, 3, "Blank = no table. 0.25% shows your exit cap -0.50% to +0.50%")
    ti = f"$B${T_ROW['t_lev_irr']}"
    on = f"AND(N($B${GRD + 1})>0,N($B${GRD + 2})>0,N({ti})>0,N({p}$B$8)>0,N($C${T_ROW['t_lev_irr']})>0)"
    top = GRD + 4
    _header_row(ws, top, ["IRR target"] + [""] * 5, {1})
    for j, k in enumerate(SN_STEPS):
        cap = f"{p}$B$8+{k}*$B${GRD + 2}"
        book.formula(ws, top, 2 + j, f'IF(OR(NOT({on}),{cap}<=0),"",{cap})', "", '0.00%', color="FFFFFF", bold=True)
        want = f"{ti}+{k}*$B${GRD + 1}"
        book.formula(ws, top + 1 + j, 1, f'IF(OR(NOT({on}),{want}<=0),"",{want})', "", '0.00%', bold=True)
        ws.cell(row=top + 1 + j, column=1).alignment = Alignment(horizontal="left")

    # ---- the math
    ws.cell(row=MA, column=1, value="The math behind it (no inputs below this line)").font = _font(NAVY, True)
    _header_row(ws, MA + 1, ["Each year, before price and loan", "Year 0"] + [f"Year {i}" for i in range(1, MAX_HOLD + 1)] + [f"Year {MAX_HOLD + 1} (exit NOI)"], {1})
    slope1 = f'IF(AND({u}$B$11="",N({u}$B$14)>0,N({u}$B$15)>0),{u}$B$14*{u}$B$15/1000,0)'
    ry, am, io = f"N({p}$B${DB + 5})", f"N({u}$B$9)", f"N({p}$B${DB + 1})"
    refi = f"AND({ry}>=1,{ry}<{H},N({p}$B${DB + 6})>0)"
    keep = f"(1-N({p}$B$9))"
    names = {M_X: "NOI before taxes that move with the price", M_S: "Taxes per $1 of price (reassessment, Quick Underwrite rows 14-15)",
             M_R: "Replacement reserves", M_K: "Capital spending", M_BAL: "Loan balance, start of year, per $1 borrowed", M_DS: "Debt service per $1 borrowed",
             M_END: "Loan balance, end of year, per $1 borrowed", M_FDS: "Debt service on a refinance loan ($)", M_FEND: "Refinance loan balance, end of year ($)",
             M_A: "Levered cash flow: fixed part (a)", M_B: "Levered cash flow: per $1 of price (b)", M_C: "Levered cash flow: per $1 of loan (c)",
             M_UA: "Unlevered cash flow: fixed part", M_SET: "Capital spending paid from money set aside at closing",
             M_EQ: "Capital spending paid with new equity that year"}
    for r, label in names.items():
        ws.cell(row=r, column=1, value=label)
    noi1 = ctx.os_vals["income"][0] - ctx.os_vals["expense"][0]  # stored values are the blank-input results, like every other tab
    small = '0.000000_);(0.000000);"-"_)'
    for i, c in enumerate(PF_YEARS):
        y = i + 1
        book.formula(ws, M_X, 3 + i, f"{p}{c}16+IF($C${M_S}>0,{b}{c}{tax},0)", noi1, MONEY)
        grow = f"{PF_YEARS[i - 1]}{M_S}*(1+IF({b}$B${tax}=\"\",N({p}$B$7),{b}$B${tax}))" if i else slope1
        book.formula(ws, M_S, 3 + i, grow, 0.0, small)
        if y > MAX_HOLD:
            continue
        nx = PF_YEARS[i + 1]
        prev = PF_YEARS[i - 1] if i else ""
        after = f"AND({refi},{y}>{ry})"
        rate = f"{p}{c}{DB + 13}"
        book.formula(ws, M_R, 3 + i, f"{p}{c}17", 0.0, MONEY)
        book.formula(ws, M_K, 3 + i, f"{p}{c}18", 0.0, MONEY)
        book.formula(ws, M_SET, 3 + i, f"{p}{c}{CP_SET}", 0.0, MONEY)
        book.formula(ws, M_EQ, 3 + i, f"{p}{c}{CP_EQ}", 0.0, MONEY)
        book.formula(ws, M_BAL, 3 + i, f"IF(OR({after},{y}>{H}),0,{f'{prev}{M_END}' if i else 1})", 1.0 if y <= 5 else 0.0, small)
        bal = f"{c}{M_BAL}"
        book.formula(ws, M_DS, 3 + i, f"IF({bal}=0,0,IF(OR({am}=0,{y}<={io}),{bal}*{rate},-PMT({rate}/12,{am}*12-12*MAX(0,{y}-1-{io}),{bal})*12))", 0.0, small)
        book.formula(ws, M_END, 3 + i, f"IF({bal}=0,0,IF({rate}=0,{bal}-{c}{M_DS},FV({rate}/12,12,{c}{M_DS}/12,-{bal})))", 1.0 if y <= 5 else 0.0, small)
        book.formula(ws, M_FDS, 3 + i, f"IF(AND({after},{y}<={H}),{p}{c}{DB + 15},0)", 0.0, MONEY)
        book.formula(ws, M_FEND, 3 + i, f"IF(AND({after},{y}<={H}),{p}{c}{DB + 18},0)", 0.0, MONEY)
        at_refi, at_sale = f"AND({refi},{y}={ry})", f"AND({y}={H},N({p}$B$8)>0)"
        cf = f"{c}{M_X}-{c}{M_R}-{c}{M_K}+{c}{M_SET}"
        sale = f"IF({at_sale},{nx}{M_X}/{p}$B$8*{keep},0)"
        live = noi1 if y <= 5 else 0.0
        book.formula(ws, M_A, 3 + i, f"IF({y}>{H},0,{cf}-{c}{M_FDS}+IF({at_refi},{p}{c}{DB + 20}+{p}{c}{DB + 21},0)+{sale}-IF({at_sale},{c}{M_FEND},0))", live, MONEY)
        book.formula(ws, M_B, 3 + i, f"IF({y}>{H},0,-{c}{M_S}-IF({at_sale},{nx}{M_S}/{p}$B$8*{keep},0))", 0.0, small)
        book.formula(ws, M_C, 3 + i, f"IF({y}>{H},0,-{c}{M_DS}-IF(OR({at_refi},{at_sale}),{c}{M_END},0))", 0.0, small)
        book.formula(ws, M_UA, 3 + i, f"IF({y}>{H},0,{cf}+{sale})", live, MONEY)
    fixed = f"N({p}$B$10)+N({p}$B${SU + 3})+N({p}$B${SU + 4})+SUM($C${M_SET}:${L}${M_SET})"
    book.formula(ws, M_A, 2, f"-({fixed}+N({p}$B${SU + 2}))", 0.0, MONEY)
    book.formula(ws, M_B, 2, f"-(1+N({p}$B${SU + 5}))", -1.0, small)
    book.formula(ws, M_C, 2, f"1-N({p}$B${SU + 1})", 1.0, small)
    book.formula(ws, M_UA, 2, f"-({fixed})", 0.0, MONEY)

    # ---- lender limits: loan <= fixed + slope x price
    _header_row(ws, LM, ["Loan limits (loan = fixed + per $1 of price x price)", "Fixed", "Per $1 of price", "", "", "How"], {1, 6})
    s, uw, rs = f"$C${M_S}", f"$B${LM + 5}", f"N({u}$B$24)"
    rate = f"N({u}$B$8)"
    const = f"IF({am}=0,{rate},-PMT({rate}/12,{am}*12,1)*12)"
    lims = [
        (L_LTV, "Max loan-to-value", f"{u}$B$40=\"\"", "0", f"{u}$B$40", "Quick Underwrite row 40"),
        (L_DSCR, "Min DSCR", f"OR(N({u}$B$41)<=0,{rate}<=0)", f"({uw}-{rs})/{u}$B$41/({const})", f"-{s}/{u}$B$41/({const})", "Quick Underwrite row 41, on year-1 net cash flow after reserves"),
        (L_DY, "Min debt yield", f"N({u}$B$42)<=0", f"{uw}/{u}$B$42", f"-{s}/{u}$B$42", "Quick Underwrite row 42"),
        (L_LOAN, "Your loan amount", f"OR(COUNT($B${L_LTV}:$B${L_DY})>0,N({u}$B$7)<=0)", f"{u}$B$7", "0", "Quick Underwrite row 7; used only when no lender limit is typed"),
    ]
    for r, label, off_when, f0, f1, how in lims:
        ws.cell(row=r, column=1, value=label)
        book.formula(ws, r, 2, f'IF({off_when},"",{f0})', "", MONEY)
        book.formula(ws, r, 3, f'IF(B{r}="","",{f1})', "", small)
        grey(r, 6, how)
    ws.cell(row=LM + 5, column=1, value="Underwritten NOI before taxes that move with the price")
    book.formula(ws, LM + 5, 2, f"{u}$B$23+IF({s}>0,{tax12}+{u}$B$20,0)", noi1, MONEY)

    # ---- each target as A + B x price + C x loan = 0
    _header_row(ws, SO, ["Each target: A + B x price + C x loan = 0", "A", "B", "C", "Price, no loan", "Price if LTV sets the loan", "If DSCR does", "If debt yield does", "If your loan does",
                         "Most you can pay"], {1})
    from .monthly_tab import MONTH_ROW, M_LAST

    def value(row: int, t: str) -> str:
        """That row's cash flows discounted at t, on the yearly or the monthly cash flows."""
        r_ = MONTH_ROW[{M_A: "a", M_B: "b", M_C: "c", M_UA: "ua"}[row]]
        return f"IF({mo},{mc}$B${r_}+NPV((1+{t})^(1/12)-1,{mc}$C${r_}:${M_LAST}${r_}),$B${row}+NPV({t},$C${row}:${L}${row}))"

    for i, (k, (label, _, _)) in enumerate(TARGETS.items()):
        r, t = SO + 1 + i, f"$B${T_ROW[k]}"
        cash = lambda c: f"({c}{M_X}-{c}{M_R}-{c}{M_K}+{c}{M_SET}+{c}{M_EQ}-{c}{M_FDS})"  # noqa: E731
        tot = lambda row: f"SUM($C${row}:INDEX($C${row}:${L}${row},{H}))"  # noqa: E731,B023
        A, B, C = {
            "t_lev_irr": tuple(value(m, t) for m in (M_A, M_B, M_C)),
            "t_em": (f"SUM($C${M_A}:${L}${M_A})+{called}+{t}*($B${M_A}-{called})", *(f"SUM($C${m}:${L}${m})+{t}*$B${m}" for m in (M_B, M_C))),
            "t_unlev_irr": (value(M_UA, t), value(M_B, t), "0"),
            "t_coc1": (f"{cash('$C$')}+{t}*($B${M_A}-$C${M_EQ})", f"-$C${M_S}+{t}*$B${M_B}", f"-$C${M_DS}+{t}*$B${M_C}"),
            "t_avg_coc": (f"({tot(M_X)}-{tot(M_R)}-{tot(M_K)}+{tot(M_SET)}+{tot(M_EQ)}-{tot(M_FDS)})/{H}+{t}*($B${M_A}-{called})", f"-{tot(M_S)}/{H}+{t}*$B${M_B}", f"-{tot(M_DS)}/{H}+{t}*$B${M_C}"),
            "t_cap": (uw, f"-({s}+{t})", "0"),
            "t_yoc": (f"INDEX($C${M_X}:${L}${M_X},{n})+{t}*($B${M_UA}+SUM($C${M_SET}:${L}${M_SET}))-{t}*SUM($C${M_K}:INDEX($C${M_K}:${L}${M_K},{n}))", f"-INDEX($C${M_S}:${L}${M_S},{n})+{t}*$B${M_B}", "0"),
        }[k]
        ws.cell(row=r, column=1, value=label)
        for col, f, fmt in ((2, A, MONEY), (3, B, small), (4, C, small)):
            book.formula(ws, r, col, f'IF({t}="","",{f})', "", fmt)
        _prices(book, ws, r, f'{t}=""')
    grey(SO + 9, 1, "A loan that helps the return (C above 0) is held to the tightest limit, so the lowest price counts; a loan that hurts it, the highest. "
         "If NOI is too low for any loan, the no-loan price is used.")

    # ---- the rows behind the grid: the sale re-priced at each exit cap, discounted at each IRR
    _header_row(ws, GF - 1, ["Behind the IRR x exit cap table", "A", "B", "C", "Price, no loan", "Price if LTV sets the loan", "If DSCR does", "If debt yield does", "If your loan does",
                             "Most you can pay"], {1})
    sale_x = f"INDEX($D${M_X}:${PF_YEARS[-1]}${M_X},{H})*{keep}"
    sale_s = f"INDEX($D${M_S}:${PF_YEARS[-1]}${M_S},{H})*{keep}"
    for i, k in enumerate(SN_STEPS):
        for j, kc in enumerate(SN_STEPS):
            r = GF + 5 * i + j
            want, cap = f"$A${top + 1 + i}", f"{get_column_letter(2 + j)}${top}"
            blank = f'OR({want}="",{cap}="")'
            ws.cell(row=r, column=1, value=f"IRR target {k:+d} step(s), exit cap {kc:+d} step(s)" if k or kc else "Your IRR target and exit cap")
            move = f"(1/{cap}-1/{p}$B$8)/(1+{want})^{H}"
            book.formula(ws, r, 2, f'IF({blank},"",{value(M_A, want)}+{sale_x}*{move})', "", MONEY)
            book.formula(ws, r, 3, f'IF({blank},"",{value(M_B, want)}-{sale_s}*{move})', "", small)
            book.formula(ws, r, 4, f'IF({blank},"",{value(M_C, want)})', "", small)
            _prices(book, ws, r, blank)
            book.formula(ws, top + 1 + i, 2 + j, f'IF(N($J{r})<=0,"",$J{r})', "", MONEY, bold=k == 0 and kc == 0)
    ws.freeze_panes = "A5"
    _widths(ws, [58, 18, 18, 18, 18, 24] + [16] * 7)
    _print_setup(ws)


def _input(ws, r: int, col: int, fmt: str) -> None:
    c = ws.cell(row=r, column=col)
    c.fill, c.number_format, c.font = INPUT_FILL, fmt, _font(BLUE)


def _loan(price: str) -> str:
    """The loan the limits allow at a price: the lowest of fixed + slope x price over the limits in use."""
    return "MIN(" + ",".join(f'IF($B${r}="",1E+99,N($B${r})+N($C${r})*{price})' for r in (L_LTV, L_DSCR, L_DY, L_LOAN)) + ")"


def _limit(price: str, loan: str) -> str:
    """Which limit that loan comes from."""
    out = '"Your loan amount"'
    for r, name in ((L_DY, "Debt yield"), (L_DSCR, "DSCR"), (L_LTV, "LTV")):
        out = f'IF(AND($B${r}<>"",ABS(N($B${r})+N($C${r})*{price}-{loan})<0.01),"{name}",{out})'
    return out


def _prices(book: Book, ws, r: int, blank: str) -> None:
    """Columns E-J of a solving row: the price with no loan, the price if each limit sets the loan, and the one that holds."""
    book.formula(ws, r, 5, f'IF(OR({blank},N($C{r})>=0),"",-$B{r}/$C{r})', "", MONEY)
    for col, lim in zip((6, 7, 8, 9), (L_LTV, L_DSCR, L_DY, L_LOAN)):
        den = f"($C{r}+$D{r}*$C${lim})"
        book.formula(ws, r, col, f'IF({blank},"",IF($B${lim}="","",IF({den}>=0,"",-($B{r}+$D{r}*$B${lim})/{den})))', "", MONEY)
    pick = f"IF(OR($D{r}=0,COUNT($F{r}:$I{r})=0),$E{r},IF($D{r}>0,MIN($F{r}:$I{r}),MAX($F{r}:$I{r})))"
    # NOI too low for any loan at that price: fall back to the no-loan price.
    book.formula(ws, r, 10, f'IF({blank},"",IF(AND(COUNT($B${L_LTV}:$B${L_LOAN})>0,$D{r}<>0),IF({_loan(f"({pick})")}<=0,$E{r},{pick}),{pick}))', "", MONEY, bold=True)
