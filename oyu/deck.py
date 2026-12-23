"""Investment committee deck (PowerPoint) from a finished Own Your Underwriting workbook.

Same rules as the memo (oyu/report.py): every number is a value saved in the workbook, shown with its cell; a blank
cell shows a dash; no market data. The look follows DESIGN.md: warm off-white canvas, ink text, teal brand mark,
gold only for the one highlight, 1px borders, and no shadows of any kind (every shape's theme style is removed so
PowerPoint can't add one).
"""

from __future__ import annotations

import io

from .report import (
    DASH,
    LEGEND,
    Fig,
    Model,
    Table,
    _ref_span,
    analytics_figs,
    market_figs,
    offer_figs,
    analytics_section,
    broker_tables,
    deal_figs,
    exit_cap_table,
    operating_table,
    present,
    two_way_tables,
    PORT_OPS_ROWS,
    portfolio_table,
    pro_forma_table,
    rent_roll_figs,
    review_items,
    t12_figs,
    unit_mix_table,
)

INK, INK2, CANVAS, SURFACE, LINE, TEAL, GOLD, GOLD_TINT = "101820", "4a5361", "f7f5ef", "ffffff", "ddd8cc", "006778", "d7a22a", "fbf3dc"
FONT = "Arial"


def to_pptx(m: Model) -> bytes:
    try:
        from pptx import Presentation
        from pptx.chart.data import CategoryChartData
        from pptx.dml.color import RGBColor
        from pptx.enum.chart import XL_CHART_TYPE
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
        from pptx.oxml.ns import qn
        from pptx.util import Inches, Pt
    except ImportError as e:  # pragma: no cover
        raise RuntimeError("The deck needs python-pptx: pip install python-pptx") from e

    rgb = RGBColor.from_string
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    d = deal_figs(m)
    port = m.is_portfolio
    keep = (lambda figs: [f for f in figs if f.ref]) if port else (lambda figs: figs)  # noqa: E731  a portfolio has no QU rows
    prop = m.text("Summary", "B5") or "Property name not printed in the files"
    as_of, period = m.text("Summary", "B6"), m.text("Summary", "B7")
    sources: list[tuple[str, list[str]]] = []  # (slide title, refs) for the last slide

    def flat(shape):
        """Drop the theme style reference: it is what gives default shapes an effect (shadow) in PowerPoint."""
        st = shape._element.find(qn("p:style"))
        if st is not None:
            shape._element.remove(st)
        return shape

    def box(slide, x, y, w, h, fill=SURFACE, line=LINE, width=0.75, shape=MSO_SHAPE.RECTANGLE):
        s = flat(slide.shapes.add_shape(shape, x, y, w, h))
        if fill:
            s.fill.solid()
            s.fill.fore_color.rgb = rgb(fill)
        else:
            s.fill.background()
        if line:
            s.line.color.rgb = rgb(line)
            s.line.width = Pt(width)
        else:
            s.line.fill.background()
        return s

    def text(slide, x, y, w, h, s, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT, italic=False, anchor=MSO_ANCHOR.TOP):
        tb = slide.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        lines = s if isinstance(s, list) else [s]
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            r = p.add_run()
            r.text = line
            f = r.font
            f.name, f.size, f.bold, f.italic, f.color.rgb = FONT, Pt(size), bold, italic, rgb(color)
        return tb

    def logo(slide):
        # Teal tile with three bars (white, gold, white), as in DESIGN.md "Logo tile".
        x, y, sz = Inches(0.5), Inches(0.38), Inches(0.3)
        t = box(slide, x, y, sz, sz, fill=TEAL, line=INK, width=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        t.adjustments[0] = 0.25
        for i, c in enumerate((SURFACE, GOLD, SURFACE)):
            box(slide, x + Inches(0.07), y + Inches(0.075 + i * 0.055), Inches(0.16), Inches(0.032), fill=c, line=None)
        text(slide, x + Inches(0.42), y + Inches(0.02), Inches(4), Inches(0.3), "Own Your Underwriting", 11, True)

    def new_slide(title: str, kicker: str = ""):
        s = prs.slides.add_slide(blank)
        bg = s.background.fill
        bg.solid()
        bg.fore_color.rgb = rgb(CANVAS)
        logo(s)
        text(s, Inches(7.3), Inches(0.42), Inches(5.53), Inches(0.3), prop, 10, color=INK2, align=PP_ALIGN.RIGHT)
        text(s, Inches(0.5), Inches(0.95), Inches(12.3), Inches(0.6), title, 26, True)
        if kicker:
            text(s, Inches(0.5), Inches(1.55), Inches(12.3), Inches(0.35), kicker, 12, color=INK2)
        return s

    def footer(slide, refs: list[str], title: str):
        sources.append((title, refs))
        text(slide, Inches(0.5), Inches(7.0), Inches(12.3), Inches(0.3),
             f"{DASH} = blank in the model. Every number is a value saved in {m.name}; the cells are listed on the last slide.",
             8, color=INK2)

    def kpi(slide, x, y, w, h, f: Fig, highlight=False):
        box(slide, x, y, w, h, fill=GOLD_TINT if highlight else SURFACE, line=INK if highlight else LINE,
            width=1.5 if highlight else 0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.08
        text(slide, x + Inches(0.18), y + Inches(0.15), w - Inches(0.36), Inches(0.3), f.label, 11, color=INK2)
        text(slide, x + Inches(0.18), y + Inches(0.48), w - Inches(0.36), Inches(0.5), f.text, 22, True)

    def kpis(slide, figs: list[Fig], top, cols=4, h=None, highlight: int | None = None):
        h = h or Inches(1.15)
        gap = Inches(0.2)
        w = int((Inches(12.33) - gap * (cols - 1)) / cols)
        for i, f in enumerate(figs):
            r, c = divmod(i, cols)
            kpi(slide, Inches(0.5) + c * (w + gap), top + r * (h + gap), w, h, f, highlight == i)

    def table(slide, t: Table, x, y, w, row_h=None, size=10, first_w=None):
        row_h = row_h or Inches(0.32)
        n_rows, n_cols = len(t.rows) + 1, len(t.header)
        gs = slide.shapes.add_table(n_rows, n_cols, x, y, w, row_h * n_rows)
        tbl = gs.table
        # No built-in table style (those carry banding and theme effects): set every fill and border by hand.
        tbl_pr = gs._element.graphic.graphicData.tbl.tblPr
        tbl_pr.set("firstRow", "0")
        tbl_pr.set("bandRow", "0")
        sid = tbl_pr.find(qn("a:tableStyleId"))
        if sid is None:
            from lxml import etree
            sid = etree.SubElement(tbl_pr, qn("a:tableStyleId"))
        sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid"
        fw = first_w or int(w * (0.34 if n_cols > 3 else 0.5))
        rest = int((w - fw) / max(1, n_cols - 1))
        tbl.columns[0].width = fw
        for c in range(1, n_cols):
            tbl.columns[c].width = rest
        for r in range(n_rows):
            tbl.rows[r].height = row_h
            for c in range(n_cols):
                cell = tbl.cell(r, c)
                cell.margin_left = cell.margin_right = Inches(0.08)
                cell.margin_top = cell.margin_bottom = Inches(0.03)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                head = r == 0
                val = str(t.header[c]) if head else t.rows[r - 1][c].text
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(INK if head else SURFACE)
                tf = cell.text_frame
                tf.paragraphs[0].text = ""
                run = tf.paragraphs[0].add_run()
                run.text = val
                run.font.name, run.font.size = FONT, Pt(size)
                run.font.bold = head or (c == 0 and val in ("Net operating income", "Total income", "Net rental income",
                                                           "Total operating expenses", "Total / average", "Total"))
                run.font.color.rgb = rgb(SURFACE if head else INK)
                tf.paragraphs[0].alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.RIGHT
                tc_pr = cell._tc.get_or_add_tcPr()
                for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    from lxml import etree
                    ln = etree.SubElement(tc_pr, qn(edge), w="9525" if edge == "a:lnB" else "0")
                    if edge == "a:lnB":
                        sf = etree.SubElement(ln, qn("a:solidFill"))
                        etree.SubElement(sf, qn("a:srgbClr"), val=LINE)
                    else:
                        etree.SubElement(ln, qn("a:noFill"))
                # PowerPoint wants the borders before the fill inside tcPr.
                fill = tc_pr.find(qn("a:solidFill"))
                if fill is not None:
                    tc_pr.remove(fill)
                    tc_pr.append(fill)
        return gs

    def refs_of(*figs_or_tables) -> list[str]:
        out = []
        for x in figs_or_tables:
            if isinstance(x, Fig):
                out.append(f"{x.label}: {x.source}")
            elif isinstance(x, Table):
                span = _ref_span(x)
                if span:
                    out.append(f"{x.title}: {span}")
        return out

    # 1. Title
    s = prs.slides.add_slide(blank)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(CANVAS)
    logo(s)
    text(s, Inches(0.9), Inches(2.3), Inches(11.5), Inches(1.2), prop, 44, True)
    hl = box(s, Inches(0.9), Inches(3.55), Inches(4.4), Inches(0.62), fill=GOLD, line=None, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    hl.adjustments[0] = 0.2
    text(s, Inches(1.05), Inches(3.6), Inches(4.2), Inches(0.55), "Investment committee", 24, True, anchor=MSO_ANCHOR.MIDDLE)
    text(s, Inches(0.9), Inches(4.5), Inches(11.5), Inches(1.2),
         [f"Rent roll as of {as_of or DASH}", f"Operating statement: {period or DASH}", f"Flags: {d['flags'].text}"], 14, color=INK2)
    text(s, Inches(0.9), Inches(6.7), Inches(11.5), Inches(0.4),
         f"Built from {m.name}. " + ("Market figures are public data or your own market file, each with its source on the Market tab; "
                                     if market_figs(m) else "No market data is included; ") + "every number traces to a cell in the model.", 10, color=INK2)

    # 2. Deal at a glance
    s = new_slide("Deal at a glance", "Price, return and debt headline numbers from the Deal Summary tab")
    g = [d["price"], d["price_unit"], d["cap_t12"], d["noi_uw"], d["loan"], d["ltv"], d["dscr"], d["irr_lev"]]
    kpis(s, g, Inches(2.1), highlight=7)
    g2 = [d["em"], d["irr_unlev"], d["coc"], d["exit_cap"]]
    kpis(s, g2, Inches(4.8))
    footer(s, refs_of(*g, *g2), "Deal at a glance")

    # 2b. Offer price (only when return targets were typed)
    of, oft, warn = offer_figs(m)
    if of:
        s = new_slide("Offer price", "The most this deal supports with every return target met, on the inputs typed in the model"
                      + (". IRR targets are on monthly cash flows" if any(f.value == "Monthly" for f in of) else ""))
        kpis(s, of[:4], Inches(2.0), highlight=0)
        kpis(s, of[4:8], Inches(3.35))
        if oft:
            table(s, oft, Inches(0.5), Inches(4.75), Inches(12.33), row_h=min(Inches(0.3), int(Inches(1.8) / (len(oft.rows) + 1))), size=10, first_w=Inches(3.6))
        if warn:
            text(s, Inches(0.5), Inches(6.62), Inches(12.3), Inches(0.3), warn, 10, True)
        footer(s, refs_of(*of, *([oft] if oft else [])), "Offer price")

    # 3. Property and rent roll (a portfolio: the properties side by side)
    rr = {f.label: f for f in rent_roll_figs(m)}
    pt = portfolio_table(m) if port else None
    if pt:
        pick = [m.find("Deal Summary", "Properties"), rr["Total units"], rr["Physical occupancy"], rr["Average in-place rent (occupied)"], rr["Loss-to-lease %"]]
        pick[3] = Fig("Avg in-place rent", pick[3].value, pick[3].ref, pick[3].number_format, True)
        s = new_slide("Properties in the portfolio", "Each property from its own files, and the price and loan split across them")
        kpis(s, pick, Inches(2.0), cols=5)
        row_h = min(Inches(0.3), int(Inches(3.4) / (len(pt.rows) + 1)))
        table(s, pt, Inches(0.5), Inches(3.4), Inches(12.33), row_h=row_h, size=9, first_w=Inches(3.0))
        footer(s, refs_of(*pick, pt), "Properties in the portfolio")
    else:
        pick = [rr[k] for k in ("Total units", "Physical occupancy", "Leased %", "Average in-place rent (occupied)", "Loss-to-lease %")]
        pick[3] = Fig("Avg in-place rent", pick[3].value, pick[3].ref, pick[3].number_format, True)  # fits the tile
        s = new_slide("Property and rent roll", f"From the rent roll as of {as_of or DASH}")
        kpis(s, pick, Inches(2.0), cols=5)
        um = unit_mix_table(m)
        if um:
            # Rows 3.5" down to 6.85", clear of the footer at 7.0"; the header wraps to two lines, so it counts as 1.5 rows.
            row_h = min(Inches(0.32), int(Inches(3.3) / (len(um.rows) + 1.5)))
            table(s, um, Inches(0.5), Inches(3.5), Inches(12.33), row_h=row_h, size=10 if row_h >= Inches(0.27) else 8, first_w=Inches(2.4))
        footer(s, refs_of(*pick, *([um] if um else [])), "Property and rent roll")

    # 3b. Rent roll analytics
    an_figs, an_tables = analytics_section(m)
    if port and an_tables:
        t = an_tables[0]
        s = new_slide("Rent roll analytics by property", "Leasing, rollover, concessions and delinquency from each property's rent roll")
        row_h = min(Inches(0.36), int(Inches(4.7) / (len(t.rows) + 1)))
        table(s, t, Inches(0.5), Inches(2.0), Inches(12.33), row_h=row_h, size=10, first_w=Inches(5.0))
        footer(s, refs_of(t), "Rent roll analytics by property")
    elif an_figs:
        short = {f.label: f for f in analytics_figs(m, short=True)}
        order = ["Leased %", "Trade-out, new leases", "Trade-out, recent leases", "New leases vs in-place (90 days)",
                 "Recent leases vs in-place (90 days)", "Rent rolling in 90 days", "Concessions burning off (12 mo)",
                 "Top 10 share of balances owed", "A/R over 60 days (current)", "Rent MTM or past lease end"]
        pick = [short[k] for k in order if k in short][:4]
        s = new_slide("Rent roll analytics", "Recent leases against the same floorplan, rent rolling soon, concessions and balances owed")
        kpis(s, pick, Inches(2.0), cols=4, h=Inches(1.05))
        lt = an_tables[0] if an_tables else None
        if lt:
            row_h = min(Inches(0.3), int(Inches(3.6) / (len(lt.rows) + 1)))
            table(s, lt, Inches(0.5), Inches(3.3), Inches(12.33), row_h=row_h, size=10 if row_h >= Inches(0.26) else 8, first_w=Inches(3.0))
        footer(s, refs_of(*pick, *([lt] if lt else [])), "Rent roll analytics")

    # 4. Operations
    tf = t12_figs(m)
    s = new_slide("In-place operations", f"Operating statement {period or DASH}, mapped to standard categories")
    ot = operating_table(m) or (portfolio_table(m, PORT_OPS_ROWS, "Operations by property") if port else None)
    if ot:
        row_h = min(Inches(0.3), int(Inches(4.85) / (len(ot.rows) + 1)))
        table(s, ot, Inches(0.5), Inches(2.0), Inches(7.9), row_h=row_h, size=9 if len(ot.rows) <= 16 else 8,
              first_w=Inches(3.1))
    side = keep([tf[2], tf[3], tf[4], tf[5]])
    for i, f in enumerate(side):
        kpi(s, Inches(8.75), Inches(2.0) + i * Inches(1.2), Inches(4.08), Inches(1.05), f, highlight=(i == 0))
    footer(s, refs_of(*([ot] if ot else []), *side), "In-place operations")

    # 4a. Market (only when market data was pulled or a market file was read)
    mkf = market_figs(m, short=True)
    if mkf:
        s = new_slide("Market", "Public data for the county and your own market file; sources and years on the Market tab")
        kpis(s, mkf[:4], Inches(2.0), cols=4, h=Inches(1.05))
        if len(mkf) > 4:
            kpis(s, mkf[4:8], Inches(3.35), cols=4, h=Inches(1.05))
        if len(mkf) > 8:
            kpis(s, mkf[8:12], Inches(4.7), cols=4, h=Inches(1.05))
        text(s, Inches(0.5), Inches(6.1), Inches(12.3), Inches(0.6),
             "Not a forecast and not comps: rent growth shown is what your market file prints. Public data: Census, BLS, HUD, FRED "
             "(not endorsed by them).", 10, color=INK2, italic=True)
        footer(s, refs_of(*mkf[:12]), "Market")

    # 4b. Broker vs actual (only when an offering memo was read)
    bt = broker_tables(m)
    if bt:
        s = new_slide("Broker vs actual", "The offering memo as printed, next to your rent roll and T-12")
        top = Inches(1.95)
        total_rows = sum(len(t.rows) + 1 for t in bt)
        rh = min(Inches(0.27), int((Inches(4.75) - Inches(0.2) * (len(bt) - 1)) / total_rows))
        for t in bt:
            table(s, t, Inches(0.5), top, Inches(12.33), row_h=rh, size=8 if rh < Inches(0.25) else 9, first_w=Inches(4.2))
            top += rh * (len(t.rows) + 1) + Inches(0.2)
        footer(s, refs_of(*bt), "Broker vs actual")

    # 5. Pro forma
    pf = pro_forma_table(m)
    n = len(pf.header) - 1 if pf else 0
    pf_title = f"{n}-year pro forma" if n else "Pro forma"
    s = new_slide(pf_title, "Year 1 starts from the T-12 and the inputs typed in the model; later years grow at the rates typed. "
                  "The sale is at the end of the hold")
    if pf:
        table(s, pf, Inches(0.5), Inches(2.0), Inches(12.33), row_h=Inches(0.34), size=10 if n <= 6 else 8,
              first_w=Inches(3.6 if n <= 6 else 2.9))
        noi = next((r for r in pf.rows if r[0].value == "Net operating income"), None)
        if noi and all(isinstance(c.value, (int, float)) for c in noi[1:]):
            cd = CategoryChartData()
            cd.categories = [str(h) for h in pf.header[1:]]
            cd.add_series("Net operating income", [c.value for c in noi[1:]])
            ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(5.3), Inches(12.33), Inches(1.6), cd).chart
            ch.has_legend = False
            ch.has_title = False
            plot = ch.plots[0]
            plot.gap_width = 60
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format, dl.number_format_is_linked = '#,##0', False
            dl.font.size, dl.font.name, dl.font.color.rgb = Pt(9 if n <= 6 else 8), FONT, rgb(INK)
            # One line per label: without wrap="none", LibreOffice breaks "2,143,836" to the bar's width ("2,143,83/6").
            dl._element.get_or_add_txPr().find(qn("a:bodyPr")).set("wrap", "none")
            ser = plot.series[0]
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(TEAL)
            ser.format.line.fill.background()
            ch.value_axis.visible = False
            ch.value_axis.has_major_gridlines = False
            ch.value_axis.minimum_scale = 0
            ca = ch.category_axis
            ca.tick_labels.font.size, ca.tick_labels.font.name = Pt(9), FONT
            ca.format.line.color.rgb = rgb(LINE)
    footer(s, refs_of(*([pf] if pf else [])), pf_title)

    # 6. Debt and returns
    s = new_slide("Debt and returns", "Base case from the Pro Forma tab; debt from the Portfolio tab" if port else
                  "Base case and downside from the Pro Forma tab; debt from Quick Underwrite")
    debt = keep([d["loan"], d["ltv"], d["debt_yield"], d["dscr"], d["max_loan"], d["binding"]])
    debt += [f for f in (d["breakeven"],) if f.ref]
    debt += [f for f in (d["equity"], d["io_years"], d["refi_proceeds"]) if f.ref]
    rets = [f for f in (d["hold"],) if f.ref] + keep([d["irr_unlev"], d["irr_lev"], d["em"], d["sale_price"], d["dn_irr"], d["dn_em"], d["dn_dscr"]])
    rets += present(d["lp_irr"], d["lp_em"], d["gp_irr"], d["gp_promote"])
    va = present(d["va_proven"], d["va_uw"])
    dt = Table("Debt", ["Debt", "Value"], [[Fig("", f.label, ""), f] for f in debt])
    rt = Table("Returns", ["Returns", "Value"], [[Fig("", f.label, ""), f] for f in rets])
    vt = Table("Value-add", ["Value-add", "Value"], [[Fig("", f.label, ""), f] for f in va]) if va else None
    left = len(debt) + 1 + (len(va) + 1 + 0.5 if va else 0)
    rows = max(left, len(rets) + 1)
    rh = min(Inches(0.4), int(Inches(4.8) / rows))  # rows 2.0" to 6.8", clear of the footer at 7.0"
    size = 11 if rh >= Inches(0.36) else 10 if rh >= Inches(0.3) else 9
    table(s, dt, Inches(0.5), Inches(2.0), Inches(5.9), row_h=rh, size=size)
    table(s, rt, Inches(6.93), Inches(2.0), Inches(5.9), row_h=rh, size=size)
    if vt:
        table(s, vt, Inches(0.5), Inches(2.0) + rh * (len(debt) + 1) + int(rh / 2), Inches(5.9), row_h=rh, size=size)
    ec = exit_cap_table(m)
    footer(s, refs_of(*debt, *rets, *va), "Debt and returns")
    grids = two_way_tables(m)
    if ec or grids:  # their own slide: they don't fit under a long debt table
        s = new_slide("Sensitivity", "Levered returns at other exit caps and prices, from the Pro Forma tab")
        x = Inches(0.5)
        if ec:
            table(s, ec, x, Inches(2.0), Inches(3.6), row_h=min(Inches(0.4), int(Inches(4.8) / (len(ec.rows) + 1))), size=11)
            x = Inches(4.4)
        for i, g in enumerate(grids):
            top = Inches(2.0) + i * Inches(2.45)
            text(s, x, top - Inches(0.05), Inches(8.4), Inches(0.3), g.title, 11, bold=True)
            table(s, g, x, top + Inches(0.3), Inches(12.83) - x, row_h=Inches(0.3), size=10, first_w=Inches(1.9))
        footer(s, refs_of(*([ec] if ec else []), *grids), "Sensitivity")

    # 7. Items to review
    items = review_items(m)
    s = new_slide("Items to review", "Errors and warnings from the Flags tab. Clear each before relying on the numbers")
    lines = [f"{sev.capitalize()}: {msg}" + (f"  ({cell})" if cell else "") for sev, msg, cell in items[:10]]
    if len(items) > 10:
        lines.append(f"... and {len(items) - 10} more on the Flags tab")
    box(s, Inches(0.5), Inches(2.0), Inches(12.33), Inches(4.7), shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.03
    text(s, Inches(0.75), Inches(2.2), Inches(11.8), Inches(4.3),
         lines or ["None. Every check on the Flags tab passed or is info only."], 13)
    footer(s, ["Flags tab"], "Items to review")

    # 8. Deal team notes (template)
    s = new_slide("Thesis, business plan and market", "For the deal team to write. This tool doesn't write the thesis or pick comps")
    for i, (head, hint) in enumerate((("Investment thesis", "Why this deal, why now, what has to be true"),
                                      ("Business plan", "Renovations, rent and expense changes, timing"),
                                      ("Market and comps", "Rent and sale comps, each with its source and date"))):
        x = Inches(0.5) + i * Inches(4.21)
        box(s, x, Inches(2.0), Inches(3.91), Inches(4.7), fill=GOLD_TINT, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.04
        text(s, x + Inches(0.22), Inches(2.2), Inches(3.5), Inches(0.4), head, 16, True)
        text(s, x + Inches(0.22), Inches(2.65), Inches(3.5), Inches(0.6), f"[{hint}]", 12, italic=True, color=INK2)

    # 9. Sources
    s = new_slide("Where every number comes from", f"Cells in {m.name}")
    lines = []
    for title, refs in sources:
        lines.append(title)
        lines += [f"    {r}" for r in refs]
    half = (len(lines) + 1) // 2
    for i, chunk in enumerate((lines[:half], lines[half:])):
        text(s, Inches(0.5) + i * Inches(6.3), Inches(2.0), Inches(6.0), Inches(4.9), chunk, 8, color=INK)
    text(s, Inches(0.5), Inches(7.0), Inches(12.3), Inches(0.3), LEGEND, 8, color=INK2)

    prs.core_properties.title = f"{prop}: investment committee"
    prs.core_properties.author = "Own Your Underwriting"
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
