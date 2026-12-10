"""Finance slides 33-40: KPIs, ARR bridge, budget vs actual, ARR vs goal, pipeline vs goal,
revenue mix, execution blockers and forecast scenarios.

Source: Figma "Hive Marketing", same section as the deck (node 1999:24834), frames 33-40.
Unlike slides 1-32, every table here is a real PowerPoint table and every chart a real
PowerPoint chart, so an agent can fill them with the seller's own numbers (hive_slides.py
`table` and `chart` in the spec) and people can edit them in PowerPoint.

All figures on these slides are made up. Units are Figma px (1 px = 0.5 pt).
"""
import copy
from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

PX = 6350
INK, INK2, GREY5, GREY4, LINE, BAR, BG = "1B1A19", "0B0A08", "6D6C6B", "A9A8A7", "E6E5E3", "D8D7D5", "F5F3F1"
TEAL, TEAL4, WARM, WARM_T = "1A6872", "2CA0AB", "F19945", "B64C1A"
TONES = {  # chip fill (colour@alpha %), chip text
    "good": ("1A6872@10", TEAL), "bad": ("F19945@16", WARM_T), "neutral": ("F5F3F1", GREY5),
    "dark": ("0B0A08", "FFFFFF"), "onteal": ("FFFFFF@16", "FFFFFF")}
NO_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid"


def px(v):
    return Emu(int(round(v * PX)))


# ---------- shared pieces (drawn with build_deck.Slide) ----------
def header(S, text1, title, body=None):
    S.text((120, 96, 1598, 67), "LT", [("M", 64, INK, 67.2, -1.92, title)], name="Title", title=True)
    if body:
        text1(S, 120, 187, 1300, 40, body, "R", 28, "808080", 39.2, name="Paragraph")
    return 299 if body else 235  # top of the body area


def chip(S, x, y, w, text, tone, size=20):
    """A rounded label with its text inside one shape, so hive_slides.py can swap the text and the tone."""
    fill, col = TONES[tone]
    S.chips.append((x, y, w, 40 if size > 20 else 36, fill, col, size, text))


def card(S, b, fill="FFFFFF", stroke=LINE, name="Card"):
    S.rect(b, fill=fill, stroke=stroke, sw=1.5 if stroke else 0, rad=28, name=name)


# ---------- post-processing on the python-pptx slide ----------
def add_chips(slide, S):
    for (x, y, w, h, fill, col, size, text) in S.chips:
        c, a = (fill.split("@") + [None])[:2]
        alpha = f'<a:alpha val="{int(a)*1000}"/>' if a else ""
        sp = parse_xml(
            f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<p:nvSpPr><p:cNvPr id="{900 + len(slide.shapes)}" name="Chip"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{int(x*PX)}" y="{int(y*PX)}"/><a:ext cx="{int(w*PX)}" cy="{int(h*PX)}"/></a:xfrm>'
            f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{c}">{alpha}</a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="none" lIns="{14*PX}" tIns="0" rIns="{14*PX}" bIns="0" anchor="ctr" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
            f'<a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="{size*50}" b="0" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-lt"/><a:cs typeface="+mj-lt"/></a:rPr>'
            f'<a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>')
        slide.shapes._spTree.append(sp)


def _run_props(rpr, size, colour, medium):
    rpr.set("lang", "en-US"); rpr.set("sz", str(int(size * 50))); rpr.set("b", "0"); rpr.set("dirty", "0")
    for tag in ("a:solidFill", "a:latin", "a:ea", "a:cs"):
        for el in rpr.findall(qn(tag)):
            rpr.remove(el)
    face = "+mj-lt" if medium else "+mn-lt"
    rpr.append(parse_xml(f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="{colour}"/></a:solidFill>'))
    for tag in ("latin", "ea", "cs"):
        rpr.append(parse_xml(f'<a:{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{face}"/>'))


def style_cell(cell, text, size=28, colour=INK, medium=False, align="l", fill=None, line_bottom=True, pad_x=0, pad_y=18):
    cell.text = text
    tf = cell.text_frame
    p = tf.paragraphs[0]
    p.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[align]
    for r in p.runs:
        _run_props(r._r.get_or_add_rPr(), size, colour, medium)
    epr = p._p.get_or_add_endParaRPr(); _run_props(epr, size, colour, medium)
    cell.margin_left = cell.margin_right = px(pad_x)
    cell.margin_top = cell.margin_bottom = px(pad_y)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:solidFill", "a:noFill"):
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
    A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    none = f'<a:{{t}} {A} w="0"><a:noFill/></a:{{t}}>'
    for t in ("lnL", "lnR", "lnT"):
        tcPr.append(parse_xml(none.format(t=t)))
    if line_bottom:
        tcPr.append(parse_xml(f'<a:lnB {A} w="{int(1.5*PX)}"><a:solidFill><a:srgbClr val="{LINE}"/></a:solidFill></a:lnB>'))
    else:
        tcPr.append(parse_xml(none.format(t="lnB")))
    tcPr.append(parse_xml(f'<a:solidFill {A}><a:srgbClr val="{fill}"/></a:solidFill>' if fill else f'<a:noFill {A}/>'))


def add_table(slide, b, name, header_row, rows, widths, aligns, total=False, size=28):
    """A native table. Row 0 is the header (small grey), the last row is a total row when total=True."""
    x, y, w, h = b
    n_rows = len(rows) + 1
    gf = slide.shapes.add_table(n_rows, len(header_row), px(x), px(y), px(w), px(h))
    gf.name = name
    tbl = gf.table
    tbl._tbl.tblPr.set("firstRow", "0"); tbl._tbl.tblPr.set("bandRow", "0")
    sid = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tbl._tbl.tblPr, qn("a:tableStyleId"))
    sid.text = NO_STYLE
    for i, cw in enumerate(widths):
        tbl.columns[i].width = px(cw)
    row_h = (h - 60) / max(1, len(rows))
    tbl.rows[0].height = px(60)
    for i in range(1, n_rows):
        tbl.rows[i].height = px(row_h)
    for j, t in enumerate(header_row):
        style_cell(tbl.cell(0, j), t, 22, GREY5, True, aligns[j], pad_x=20 if j in (0, len(header_row) - 1) else 12, pad_y=12)
    for i, row in enumerate(rows, 1):
        is_total = total and i == n_rows - 1
        for j, t in enumerate(row):
            tone = None
            if t.startswith("[good]"):
                t, tone = t[6:], TEAL
            elif t.startswith("[bad]"):
                t, tone = t[5:], WARM_T
            style_cell(tbl.cell(i, j), t, size, tone or (INK2 if j == 0 or is_total else INK), j == 0 or is_total or bool(tone),
                       aligns[j], fill=BG if is_total else None, line_bottom=not is_total and i < n_rows - 1,
                       pad_x=20 if j in (0, len(row) - 1) else 12)
    return gf


def _sppr_fill(el_with_sppr, colour=None, alpha=None, line=None):
    """Set a:solidFill / a:noFill on a c:spPr."""
    sppr = el_with_sppr.find(qn("c:spPr"))
    if sppr is None:
        sppr = etree.SubElement(el_with_sppr, qn("c:spPr"))
    for c in list(sppr):
        sppr.remove(c)
    A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    if colour:
        al = f'<a:alpha val="{alpha*1000}"/>' if alpha else ""
        sppr.append(parse_xml(f'<a:solidFill {A}><a:srgbClr val="{colour}">{al}</a:srgbClr></a:solidFill>'))
    else:
        sppr.append(parse_xml(f'<a:noFill {A}/>'))
    if line:
        sppr.append(parse_xml(f'<a:ln {A} w="{int(line[1]*PX)}"><a:solidFill><a:srgbClr val="{line[0]}"/></a:solidFill></a:ln>'))
    else:
        sppr.append(parse_xml(f'<a:ln {A}><a:noFill/></a:ln>'))


def style_chart(chart, size_px=22, value_axis=False, legend=True):
    chart.font.size = Pt(size_px / 2)
    chart.font.name = "Geist"
    chart.font.color.rgb = RGBColor.from_string(GREY5)
    chart.has_title = False
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(10)
    try:
        ca = chart.category_axis
        ca.has_major_gridlines = False
        ca.format.line.color.rgb = RGBColor.from_string(LINE)
        ca.format.line.width = Pt(1)
        ca.tick_labels.font.size = Pt(size_px / 2 + 1)
        ca.tick_labels.font.color.rgb = RGBColor.from_string(GREY5)
        va = chart.value_axis
        va.has_major_gridlines = value_axis
        if value_axis:
            va.major_gridlines.format.line.color.rgb = RGBColor.from_string(LINE)
            va.major_gridlines.format.line.width = Pt(0.75)
        va.visible = value_axis
        va.format.line.fill.background()
        va.tick_labels.font.size = Pt(size_px / 2)
    except Exception:
        pass


def labels(series, num_fmt, colour, size_px=28, pos=None, medium=True):
    dl = series.data_labels
    dl.show_value = True
    dl.number_format = num_fmt
    dl.number_format_is_linked = False
    dl.font.size = Pt(size_px / 2)
    dl.font.color.rgb = RGBColor.from_string(colour)
    dl.font.name = "Geist Medium" if medium else "Geist"
    if pos is not None:
        dl.position = pos


def bridge_values(start, steps, end_label):
    """Waterfall as a stacked column chart: an invisible base plus increase, decrease and total."""
    cats, base, up, down, tot = [start[0]], [0], [0], [0], [start[1]]
    run = start[1]
    for label, v in steps:
        cats.append(label)
        lo = round(run + min(0, v), 9)
        base.append(lo); up.append(max(0, v)); down.append(max(0, -v)); tot.append(0)
        run = round(run + v, 9)
    cats.append(end_label); base.append(0); up.append(0); down.append(0); tot.append(run)
    return cats, {"Base": base, "Increase": up, "Decrease": down, "Total": tot}


def add_bridge(slide, b, name, start, steps, end_label, num_fmt='"$"0.0"M"'):
    cats, ser = bridge_values(start, steps, end_label)
    cd = CategoryChartData(); cd.categories = cats
    for k, v in ser.items():
        cd.add_series(k, v)
    x, y, w, h = b
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, px(x), px(y), px(w), px(h), cd)
    gf.name = name
    ch = gf.chart
    style_chart(ch, legend=False)
    plot = ch.plots[0]; plot.gap_width = 60; plot.overlap = 100
    s_base, s_up, s_down, s_tot = plot.series
    _sppr_fill(s_base._element, None)
    _sppr_fill(s_up._element, TEAL4); _sppr_fill(s_down._element, WARM); _sppr_fill(s_tot._element, TEAL)
    # first total (opening) in grey
    pt = s_tot.points[0]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = RGBColor.from_string(BAR)
    pos_fmt = num_fmt.replace('"$"', '"+$"') + ";;;"
    neg_fmt = num_fmt.replace('"$"', '"−$"') + ";;;"
    labels(s_up, pos_fmt, TEAL, pos=XL_LABEL_POSITION.INSIDE_END)
    labels(s_down, neg_fmt, WARM_T, pos=XL_LABEL_POSITION.INSIDE_END)
    labels(s_tot, num_fmt + ";;;", INK, pos=XL_LABEL_POSITION.INSIDE_END)
    # labels in white on the coloured bars read better
    for s, col in ((s_up, "FFFFFF"), (s_down, "FFFFFF"), (s_tot, "FFFFFF")):
        s.data_labels.font.color.rgb = RGBColor.from_string(col)
    s_tot.points[0].data_label.font.color.rgb = RGBColor.from_string(INK)
    set_bridge_axis(ch, start, steps)
    return gf


def set_bridge_axis(ch, start, steps):
    """Start the value axis below the lowest level so the movements are visible (like the Figma slide)."""
    import math
    levels, run = [start[1]], start[1]
    for _, v in steps:
        run += v; levels.append(run)
    lo, hi = min(levels), max(levels)
    span = max(hi - lo, abs(hi) * 0.05, 1e-9)
    step = 10 ** math.floor(math.log10(span))
    floor = math.floor((lo - span * 1.2) / step) * step
    ch.value_axis.minimum_scale = max(0, floor) if lo >= 0 else floor
    return ch.value_axis.minimum_scale


def add_bars(slide, b, name, chart_type, cats, series, colours, num_fmt, label_colours=None, gap=80, overlap=None, legend=True, label_pos=None, axis_min=None):
    cd = CategoryChartData(); cd.categories = cats
    for k, v in series.items():
        cd.add_series(k, v)
    x, y, w, h = b
    gf = slide.shapes.add_chart(chart_type, px(x), px(y), px(w), px(h), cd)
    gf.name = name
    ch = gf.chart
    style_chart(ch, legend=legend)
    plot = ch.plots[0]; plot.gap_width = gap
    if overlap is not None:
        plot.overlap = overlap
    if chart_type in (XL_CHART_TYPE.BAR_CLUSTERED, XL_CHART_TYPE.BAR_STACKED, XL_CHART_TYPE.BAR_STACKED_100):
        ch.category_axis.reverse_order = True  # first category and first series on top, as people read
    for i, s in enumerate(plot.series):
        col = colours[i % len(colours)]
        _sppr_fill(s._element, col)
        labels(s, num_fmt, (label_colours or [INK] * 9)[i % 9], 24, pos=label_pos)
    if axis_min is not None:
        ch.value_axis.minimum_scale = axis_min
    return gf


# ---------- the slides ----------
def kpi_slide(S, text1):
    # Three cards at most, with room around every number (Stoffe: "luftigt, med bra spacing").
    # The card hugs its content: label, then the delta chip above the number, then the number.
    top = header(S, text1, "ARR is behind goal, retention and cash are on plan",
                 "Three numbers that show the state of the business, each against plan.")
    kpis = [("ARR", "$12.4M", "−5% vs goal", "bad"), ("Net revenue retention", "101%", "+1 pt vs plan", "good"),
            ("Cash at bank", "$8.2M", "+6% vs plan", "good")]
    gap, pad = 48, 64
    cw = (1680 - 2 * gap) / 3
    y = top + 64
    ch = pad + 36 + 96 + 40 + 28 + 120 + pad
    for i, (lab, num, delta, tone) in enumerate(kpis):
        x = 120 + i * (cw + gap)
        card(S, (x, y, cw, ch), name="KPI card")
        text1(S, x + pad, y + pad, cw - 2 * pad, 36, lab, "M", 28, GREY5, 36.4, name="KPI label")
        chip(S, x + pad, y + ch - pad - 120 - 28 - 40, 260, delta, tone, size=22)
        text1(S, x + pad, y + ch - pad - 120, cw - 2 * pad, 120, num, "M", 120, TEAL, 120, -4.8, name="KPI number")


def bridge_slide(S, text1):
    top = header(S, text1, "ARR grew $0.4M as new business outpaced churn",
                 "Movement in ARR from 1 January to 31 December, USD millions. Axis starts at $10M.")
    S.native.append(("bridge", (120, top + 40, 1680, 900 - top - 60), "Chart · ARR bridge",
                     dict(start=("Opening ARR", 12.0), steps=[("New logos", 0.9), ("Expansion", 0.6), ("Contraction", -0.3), ("Churn", -0.8)],
                          end_label="Closing ARR")))


def budget_slide(S, text1):
    top = header(S, text1, "Lower costs protect EBITDA as revenue falls short",
                 "Profit and loss, year to date, USD thousands. A positive variance is favourable.")
    # The card hugs the rows, so the white space sits below the table (6 rows of numbers at most).
    card(S, (120, top + 40, 1680, 60 + 6 * 72 + 48), name="Table card")
    S.native.append(("table", (160, top + 52, 1600, 60 + 6 * 72), "Table · Budget vs actual", dict(
        header_row=["", "Actual", "Budget", "Variance", "Variance %"],
        rows=[["Revenue", "11,850", "12,300", "[bad]−450", "[bad]−3.7%"],
              ["Gross margin", "9,720", "10,080", "[bad]−360", "[bad]−3.6%"],
              ["Sales and marketing", "3,410", "3,700", "[good]+290", "[good]+7.8%"],
              ["Research and development", "3,050", "3,200", "[good]+150", "[good]+4.7%"],
              ["General and administration", "1,560", "1,600", "[good]+40", "[good]+2.5%"],
              ["EBITDA", "1,700", "1,580", "[good]+120", "[good]+7.6%"]],
        widths=[600, 250, 250, 250, 250], aligns=["l", "r", "r", "r", "r"], total=True, size=28)))


def goal_slide(S, text1):
    # One big number, bottom-aligned with the chart's baseline; one series, values above the bars.
    # The goal sits in the title and the text, not as bars, so the bars can fill the height.
    top = header(S, text1, "ARR is tracking at 95% of the full-year goal",
                 "Quarter-end ARR, USD millions. Q4 is forecast. Axis starts at $11.6M.")
    base = 900 - 56
    text1(S, 120, base - 120 - 24 - 120, 560, 118, "95%", "M", 128, TEAL, 117.8, -5.12, name="Stat number")
    text1(S, 120, base - 120, 520, 120, "of the $13.0M full-year goal. The $0.6M gap is mostly new logos that slipped to next year.",
          "M", 31, INK, 40.3, -0.31, name="Stat label")
    S.native.append(("bars", (800, top + 40, 1000, 900 - top - 40), "Chart · ARR vs goal", dict(
        chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED, cats=["Q1", "Q2", "Q3", "Q4 forecast"],
        series={"ARR": [12.1, 12.2, 12.3, 12.4]},
        colours=[TEAL], label_colours=[INK], num_fmt='"$"0.0"M"', gap=60, legend=False,
        label_pos=XL_LABEL_POSITION.OUTSIDE_END, axis_min=11.6)))


def pipeline_slide(S, text1):
    top = header(S, text1, "Expansion is on target, new business pipeline is short",
                 "Qualified pipeline by motion against the pipeline goal for next quarter, USD millions.")
    card(S, (120, top, 1680, 900 - top), name="Chart card")
    S.native.append(("bars", (164, top + 24, 1592, 900 - top - 48), "Chart · Pipeline vs goal", dict(
        chart_type=XL_CHART_TYPE.BAR_CLUSTERED, cats=["New business", "Expansion", "Partner-sourced", "Renewal uplift"],
        series={"Pipeline": [1.4, 0.9, 0.5, 0.3], "Goal": [2.0, 0.8, 0.9, 0.3]},
        colours=[TEAL, BAR], label_colours=[TEAL, GREY5], num_fmt='"$"0.0"M"', gap=50, overlap=-10)))


def mix_slide(S, text1):
    top = header(S, text1, "Newer products grew from 12% to 18% of ARR",
                 "ARR by product line at year end, share of total and change in USD millions.")
    S.native.append(("bars", (120, top, 1680, 250), "Chart · Revenue mix", dict(
        chart_type=XL_CHART_TYPE.BAR_STACKED_100, cats=["Last year", "This year"],
        series={"Core platform": [0.62, 0.55], "Analytics": [0.26, 0.27], "New products": [0.12, 0.18]},
        colours=[BAR, GREY4, TEAL], label_colours=[INK, "FFFFFF", "FFFFFF"], num_fmt="0%", gap=40, overlap=100)))
    # Cards keep their frame (an airy slide is not a bare one); the delta chip sits right of the amount.
    y = top + 250 + 96
    cw = (1680 - 64) / 3
    ch = 232
    for i, (nm, v, d, tone) in enumerate((("Core platform", "$6.8M", "−$0.6M vs last year", "bad"),
                                          ("Analytics", "$3.4M", "+$0.2M vs last year", "good"),
                                          ("New products", "$2.2M", "+$0.8M vs last year", "good"))):
        x = 120 + i * (cw + 32)
        card(S, (x, y, cw, ch), name="Product card")
        text1(S, x + 48, y + 48, cw - 96, 34, nm, "M", 26, GREY5, 33.8, name="Product name")
        text1(S, x + 48, y + ch - 48 - 60, 220, 60, v, "M", 64, TEAL if i == 2 else INK, 58.9, -1.92, name="Product ARR")
        chip(S, x + 48 + 220 + 16, y + ch - 48 - 48, 230, d, tone)


def blockers_slide(S, text1):
    top = header(S, text1, "Two blockers put $0.6M of next year's ARR at risk")
    card(S, (120, top, 1680, 520), name="Table card")
    S.native.append(("table", (160, top + 12, 1600, 480), "Table · Blockers", dict(
        header_row=["Blocker", "ARR at risk", "Owner", "Status", "Next step"],
        rows=[["Partner contracts unsigned", "$0.3M", "Partnerships", "[bad]Off track", "Sign two reseller agreements by 31 January"],
              ["Slow security reviews", "$0.3M", "Sales", "[bad]At risk", "Share a standard security pack before review"],
              ["New product pricing open", "$0.1M", "Product", "[good]On track", "Approve price list at the next leadership meeting"]],
        widths=[400, 190, 210, 190, 610], aligns=["l", "l", "l", "l", "l"], total=False, size=26)))
    # Notes have no coloured background (one accent per slide).
    text1(S, 120, top + 576, 1300, 30, "Decision needed: approve the standard security pack before reviews start",
          "M", 24, INK, 31.2, name="Decision text")


def scenario_slide(S, text1):
    top = header(S, text1, "The base case lands at $13.1M ARR next year",
                 "Closing ARR next year under three sets of assumptions, from today's $12.4M.")
    cw = (1680 - 48) / 3
    sc = [("Downside", "$12.5M", "+1% ARR growth", ["Churn rises to 10%", "Half of new logo pipeline slips", "No partner deals close"], False),
          ("Base case", "$13.1M", "+6% ARR growth", ["Churn holds at 8%", "New business at today's win rate", "Two partner deals close"], True),
          ("Upside", "$13.8M", "+11% ARR growth", ["Churn falls to 6%", "Win rate improves by 5 points", "Four partner deals close"], False)]
    for i, (nm, v, g, items, hi) in enumerate(sc):
        x = 120 + i * (cw + 24)
        card(S, (x, top, cw, 900 - top), fill=TEAL if hi else "FFFFFF", stroke=None if hi else LINE, name="Scenario card")
        fg = "FFFFFF" if hi else INK
        text1(S, x + 48, top + 48, cw - 96, 36, nm, "M", 28, "FFFFFF" if hi else GREY5, 36.4, name="Scenario name")
        text1(S, x + 48, top + 108, cw - 96, 96, v, "M", 104, "FFFFFF" if hi else TEAL, 95.7, -4.16, name="Scenario ARR")
        chip(S, x + 48, top + 224, 230, g, "onteal" if hi else "neutral")
        ly = 900 - 48 - 3 * 34 - 2 * 16 - 28
        S.rect((x + 48, ly, cw - 96, 1.5), fill="FFFFFF@30" if hi else LINE, name="Divider")
        for j, a in enumerate(items):
            yy = ly + 28 + j * 50
            S.rect((x + 48, yy + 13, 8, 8), fill="FFFFFF" if hi else TEAL, ellipse=True, name="Dot")
            text1(S, x + 70, yy, cw - 118, 34, a, "R", 24, fg, 33.6, name="Assumption")


SLIDES = [
    (33, "Finance · KPI overview", kpi_slide, "Three KPI cards, each with a number and a delta against plan or goal. For six KPIs use the slide twice; never squeeze more cards in. Swap the tone of a delta chip with `tone`."),
    (34, "Finance · ARR bridge", bridge_slide, "Waterfall from opening to closing value (ARR, revenue, cash). Real chart: fill it with `chart` and a `bridge`."),
    (35, "Finance · Budget vs actual", budget_slide, "A real table of up to 6 rows of numbers: P&L, budget vs actual, any line items with columns. Split longer tables over several slides. Fill it with `table`."),
    (36, "Finance · ARR vs goal", goal_slide, "One big number bottom-aligned with a real column chart of one value per period; the goal goes in the title and text. Fill it with `chart`; set the axis start so the bars show the difference."),
    (37, "Finance · Pipeline vs goal", pipeline_slide, "A real bar chart comparing two values per category (pipeline vs goal, actual vs budget per team). Fill it with `chart`."),
    (38, "Finance · Revenue mix", mix_slide, "A real 100% stacked bar chart of shares over two periods, with three cards below. Fill it with `chart`."),
    (39, "Finance · Execution blockers", blockers_slide, "A real table for risks, blockers or actions with owner and status (3 rows at most), and a decision line. Fill it with `table`."),
    (40, "Finance · Forecast scenarios", scenario_slide, "Three scenario cards (downside, base, upside) with a number and three assumptions each."),
]


def build_native(slide, S):
    add_chips(slide, S)
    for kind, b, name, kw in S.native:
        if kind == "table":
            add_table(slide, b, name, **kw)
        elif kind == "bridge":
            add_bridge(slide, b, name, **kw)
        elif kind == "bars":
            add_bars(slide, b, name, **kw)
