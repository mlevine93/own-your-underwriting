"""The "A/R Aging" tab: who owes what and how old it is, current residents apart from past ones.

Each resident's buckets are as printed on the report (blue, with the line they came from). The summary at the top is
live SUMIFS over that table, so a corrected cell flows up. Each current resident's net balance sits next to the
rent roll balance for that unit with a "Matches?" check. Nothing here feeds the model: A/R is context for bad debt
and collections, not income.
"""

from __future__ import annotations

from .ar import BUCKETS, Aging
from .workbook import (
    GREY,
    MONEY2,
    NAVY,
    SECTION_FILL,
    Book,
    Ctx,
    _font,
    _header_row,
    _print_setup,
    _title_block,
    _widths,
)

AR_SHEET = "AR Aging"  # "/" isn't allowed in a sheet name
CUR, PAST = "Current", "Past"
HEAD = ["Unit", "Resident", "Name", "Status", "Current or past"] + [f"{b} days" for b in BUCKETS] + [
    "Owed", "Prepaid / credits", "Net", "Rent roll balance", "Matches rent roll?", "Where on the A/R report"]
FIRST = 22  # first resident row; the summary above it has a fixed height


def ar_tab(book: Book, ctx: Ctx) -> None:
    ag: Aging = ctx.report.ar  # type: ignore[assignment]
    ws = book.sheet(AR_SHEET, grid=False)
    _title_block(book, ws, ctx, f"A/R aging: {ag.name}" + (f" (as of {ag.as_of[0]:%m/%d/%Y})" if ag.as_of else ""), len(HEAD))
    ws.cell(row=5, column=1, value="Blue = as printed on the A/R report. Past residents have moved out: what they owe is mostly a future "
            "write-off, not rent you'll collect. Nothing on this tab feeds the model.").font = _font(GREY, italic=True)

    rows = list(ag.residents)
    last = FIRST + max(len(rows), 1) - 1
    rr_bal = {unit: (bal, ref) for unit, _net, _r, bal, ref in ag.rent_roll_check}
    missing = [(unit, bal, ref) for unit, net, _r, bal, ref in ag.rent_roll_check if net is None]
    last_all = last + len(missing)

    # Summary: rows 7-17, live over the table below.
    _header_row(ws, 7, ["Summary", "Current / notice", "Past (moved out)", "All residents"], {1})
    sums = [("b", i) for i in range(4)] + [("owed", None), ("pre", None), ("net", None)]
    labels = [f"{b} days" for b in BUCKETS] + ["Owed", "Prepaid / credits", "Net"]
    col_of = {("b", i): "FGHI"[i] for i in range(4)} | {("owed", None): "J", ("pre", None): "K", ("net", None): "L"}
    for k, (key, lab) in enumerate(zip(sums, labels)):
        r = 8 + k
        ws.cell(row=r, column=1, value=lab).font = _font(bold=lab == "Net")
        col = col_of[key]
        for c, who in ((2, ag.current), (3, ag.past), (4, ag.residents)):
            v = _value(who, key)
            if c == 4:
                book.formula(ws, r, c, f"SUM({col}{FIRST}:{col}{last})", v, MONEY2, bold=lab == "Net")
            else:
                tag = CUR if c == 2 else PAST
                book.formula(ws, r, c, f'SUMIFS({col}{FIRST}:{col}{last},$E${FIRST}:$E${last},"{tag}")', v, MONEY2, bold=lab == "Net")
    r = 15
    ws.cell(row=r, column=1, value="Residents with a balance owed")
    book.formula(ws, r, 2, f'COUNTIFS($E${FIRST}:$E${last},"{CUR}",J{FIRST}:J{last},">0")', sum(1 for x in ag.current if x.owed > 0), "0")
    book.formula(ws, r, 3, f'COUNTIFS($E${FIRST}:$E${last},"{PAST}",J{FIRST}:J{last},">0")', sum(1 for x in ag.past if x.owed > 0), "0")
    book.formula(ws, r, 4, f"B{r}+C{r}", sum(1 for x in ag.residents if x.owed > 0), "0")
    r = 16
    ws.cell(row=r, column=1, value="Over 60 days, share of owed")
    for c, who, col in ((2, ag.current, "B"), (3, ag.past, "C"), (4, ag.residents, "D")):
        owed = sum(x.owed for x in who)
        v = round(sum(x.buckets[2] + x.buckets[3] for x in who) / owed, 6) if owed else ""
        book.formula(ws, r, c, f'IF({col}12=0,"",({col}10+{col}11)/{col}12)', v, "0.0%")
    r = 17
    n_match = sum(1 for unit, net, _r, bal, _ in ag.rent_roll_check if net is not None and bal is not None and abs(bal - net) <= 0.01)
    ws.cell(row=r, column=1, value="Current residents matching the rent roll balance")
    if ag.rent_roll_check:
        book.formula(ws, r, 2, f'COUNTIF(N{FIRST}:N{last_all},"yes")&" of "&COUNTA(N{FIRST}:N{last_all})', f"{n_match} of {len(ag.rent_roll_check)}")
    else:
        ws.cell(row=r, column=2, value="no rent roll balances to compare").font = _font(GREY, italic=True)

    ws.cell(row=20, column=1, value="Residents").font = _font(NAVY, True)
    _header_row(ws, FIRST - 1, HEAD, {1, 2, 3, 4, 5, 14, 15})
    for i, x in enumerate(rows):
        r = FIRST + i
        for c, v in enumerate([x.unit, x.resident, x.name, x.status], start=1):
            book.value(ws, r, c, v or None)
        ws.cell(row=r, column=5, value=PAST if x.past else CUR)
        for b in range(4):
            book.value(ws, r, 6 + b, x.buckets[b], MONEY2)
        book.formula(ws, r, 10, f"SUM(F{r}:I{r})", x.owed, MONEY2)
        book.value(ws, r, 11, x.prepay, MONEY2)
        book.formula(ws, r, 12, f"J{r}+K{r}", x.net, MONEY2)
        if not x.past and x.unit in rr_bal and rr_bal[x.unit][0] is not None:
            bal, _ = rr_bal[x.unit]
            book.value(ws, r, 13, bal, MONEY2)
            # A unit with two residents on the A/R is compared on their combined net.
            book.formula(ws, r, 14, f'IF(ABS(SUMIFS(L${FIRST}:L${last},A${FIRST}:A${last},A{r},E${FIRST}:E${last},"{CUR}")-M{r})<=0.01,"yes","no")',
                         "yes" if abs(bal - sum(y.net for y in ag.current if y.unit == x.unit)) <= 0.01 else "no")
        elif not x.past and ag.rent_roll_check:
            ws.cell(row=r, column=14, value="no rent roll balance").font = _font(GREY, italic=True)
        ws.cell(row=r, column=15, value=x.total_ref + (f" (resident line {x.ref})" if x.ref != x.total_ref else "")).font = _font(GREY)
    for j, (unit, bal, ref) in enumerate(missing):
        r = last + 1 + j
        book.value(ws, r, 1, unit)
        ws.cell(row=r, column=3, value="On the rent roll with a balance, not on the A/R aging").font = _font(GREY, italic=True)
        book.value(ws, r, 13, bal, MONEY2)
        ws.cell(row=r, column=14, value="no").font = _font(bold=True)
        ws.cell(row=r, column=15, value=f"rent roll {ref}").font = _font(GREY)
    if not rows:
        ws.cell(row=FIRST, column=1, value="No resident lines read: see Flags").font = _font(GREY, italic=True)
    for c in range(1, len(HEAD) + 1):
        ws.cell(row=20, column=c).fill = SECTION_FILL
    ws.freeze_panes = f"B{FIRST}"
    _widths(ws, [10, 12, 24, 12, 10, 12, 12, 12, 12, 12, 12, 12, 14, 14, 40])
    _print_setup(ws)


def _value(who, key) -> float:
    kind, i = key
    if kind == "b":
        return round(sum(x.buckets[i] for x in who), 2)
    if kind == "owed":
        return round(sum(x.owed for x in who), 2)
    if kind == "pre":
        return round(sum(x.prepay for x in who), 2)
    return round(sum(x.net for x in who), 2)
