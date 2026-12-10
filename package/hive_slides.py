"""Hive slides: build on-brand Hive Streaming decks from the slide library, and check them.

Works in Claude's and ChatGPT's code tools. Needs python-pptx and Pillow (both are there).
uharfbuzz is used when installed (exact kerning); otherwise Pillow with a calibrated factor.

  python hive_slides.py build spec.json          build a deck from library slides
  python hive_slides.py check "My deck.pptx"     find lone last words, text that does not fit, text off the slide
  python hive_slides.py render "My deck.pptx"    PNG per slide with LibreOffice, when it is installed (Claude)
  python hive_slides.py texts 12                 list the swappable texts and images of library slide 12

Spec:
{"output": "Acme - Hive.pptx",
 "slides": [
   {"from": 1,  "text": {"<exact current text>": "<new text>"}},
   {"from": 12, "text": {"90%": "94%"}, "delete": ["Customer descriptor"]},
   {"from": 17, "image": {"Photo · camera crew filming executive": "my-photo.jpg"}},
   {"from": 35, "table": {"Table · Budget vs actual": [["", "Actual", "Budget"], ["Revenue", "11,850", "12,300"]]}},
   {"from": 36, "chart": {"Chart · ARR vs goal": {"categories": ["Q1", "Q2"], "series": {"ARR": [1, 2]}, "axis_min": 0.5}}},
   {"from": 34, "chart": {"Chart · ARR bridge": {"start": ["Opening ARR", 12.0], "steps": [["New logos", 0.9]], "end": "Closing ARR"}}},
   {"from": 33, "tone": {"+3% vs plan": "good"}}
 ]}
Tables and charts on the finance slides (33-40) are real PowerPoint objects: fill them with
`table` and `chart` instead of turning the numbers into text. See SKILL.md.
"""
import copy, json, os, shutil, subprocess, sys
from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_LABEL_POSITION
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.parts.chart import ChartPart
from pptx.parts.embeddedpackage import EmbeddedXlsxPart

HERE = os.path.dirname(os.path.abspath(__file__))
LIBRARY = os.path.join(HERE, "Hive slide library.pptx")
FONTS = {"M": os.path.join(HERE, "fonts", "Geist-Medium.ttf"), "R": os.path.join(HERE, "fonts", "Geist-Regular.ttf")}
PX = 6350                 # EMU per Figma px; the canvas is 1920 x 1080 px
KERN_COMP = 0.010         # extra tracking the library adds because PowerPoint for Mac skips Geist's kerning
BOX_ROOM = 1.04           # wrapping boxes are 4 % wider than the measured line, so PowerPoint never re-breaks
PIL_FACTOR = 0.987        # Pillow without kerning measures about 1.3-2.5 % wide; this keeps it on the safe side

# ---------- measuring ----------
EXACT = True
try:
    import uharfbuzz as hb
    _HB = {}
    def _advance(s, wt):
        if wt not in _HB:
            face = hb.Face(hb.Blob.from_file_path(FONTS[wt]))
            _HB[wt] = (hb.Font(face), face.upem)
        font, upem = _HB[wt]
        buf = hb.Buffer(); buf.add_str(s); buf.guess_segment_properties()
        hb.shape(font, buf, {"kern": True, "liga": True})
        return sum(p.x_advance for p in buf.glyph_positions) / upem
except ImportError:
    EXACT = False
    _PIL = {}
    def _advance(s, wt):
        if wt not in _PIL:
            _PIL[wt] = ImageFont.truetype(FONTS[wt], 1000)
        return _PIL[wt].getlength(s) / 1000 * PIL_FACTOR

def text_width(s, wt, size_px, tracking_px=0.0):
    """Width in px of one line set in Geist (wt 'M' or 'R') at size_px, like Figma sets it."""
    return _advance(s, wt) * size_px + tracking_px * len(s)

def wrap_lines(text, wt, size_px, tracking_px, width_px):
    """Break text at the box width, then move words down so the last line is never a lone word."""
    lines = []
    for w in text.split(" "):
        if lines and text_width(lines[-1] + " " + w, wt, size_px, tracking_px) <= width_px + 0.5:
            lines[-1] += " " + w
        else:
            lines.append(w)
    while len(lines) >= 2 and " " not in lines[-1]:
        prev = lines[-2].rsplit(" ", 1)
        if len(prev) < 2 or text_width(prev[1] + " " + lines[-1], wt, size_px, tracking_px) > width_px * 1.02:
            break
        lines[-2], lines[-1] = prev[0], prev[1] + " " + lines[-1]
    return lines

# ---------- reading shapes ----------
def shape_text(sp):
    if not sp.has_text_frame:
        return None
    paras = []
    for p in sp.text_frame._txBody.iterchildren(qn("a:p")):
        parts = []
        for el in p.iterchildren():
            if el.tag == qn("a:r"):
                parts.append(el.findtext(qn("a:t")) or "")
            elif el.tag == qn("a:br"):
                parts.append(" ")
        paras.append("".join(parts))
    t = "⏎".join(paras).strip()
    return t or None

def run_style(rpr):
    """(weight, size px, tracking px as Figma had it) from a run's properties."""
    size = int(rpr.get("sz", "2400")) / 50 if rpr is not None else 24
    spc = int(rpr.get("spc", "0")) / 50 if rpr is not None else 0
    latin = rpr.find(qn("a:latin")) if rpr is not None else None
    wt = "M" if latin is not None and latin.get("typeface") in ("+mj-lt", "Geist Medium") else "R"
    return wt, size, spc + KERN_COMP * size

def first_rpr(sp):
    r = sp.text_frame._txBody.find(".//" + qn("a:r"))
    return r.find(qn("a:rPr")) if r is not None else None

# ---------- building ----------
def set_text(sp, new):
    body = sp.text_frame._txBody
    paras = list(body.iterchildren(qn("a:p")))
    ppr = paras[0].find(qn("a:pPr"))
    rpr = first_rpr(sp)
    rpr = copy.deepcopy(rpr) if rpr is not None else None
    for p in paras:
        body.remove(p)
    wt, size, ls = run_style(rpr)
    bodypr = body.find(qn("a:bodyPr"))
    wrap = bodypr.get("wrap")
    width = sp.width / PX / (BOX_ROOM if wrap != "none" else 1)
    if wrap == "none" and any(text_width(p, wt, size, ls) > width + 1 for p in new.split("⏎")):
        print(f"WARNING: “{new[:50]}” is longer than the one-line slot it replaces. It now wraps; check the slide.")
        bodypr.set("wrap", "square"); sp.width = int(sp.width * BOX_ROOM); wrap = "square"
    for para in new.split("⏎"):
        lines = wrap_lines(para, wt, size, ls, width) if wrap != "none" else [para]
        p = etree.SubElement(body, qn("a:p"))
        if ppr is not None:
            p.append(copy.deepcopy(ppr))
        for i, ln in enumerate(lines):
            if i:
                br = etree.SubElement(p, qn("a:br"))
                if rpr is not None:
                    br.append(copy.deepcopy(rpr))
            r = etree.SubElement(p, qn("a:r"))
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            etree.SubElement(r, qn("a:t")).text = ln

def set_image(slide, sp, path, workdir):
    im = Image.open(path).convert("RGBA")
    box = sp.width / sp.height
    if im.width / im.height > box:
        nw = int(im.height * box); x0 = (im.width - nw) // 2
        im = im.crop((x0, 0, x0 + nw, im.height))
    else:
        nh = int(im.width / box); y0 = (im.height - nh) // 2
        im = im.crop((0, y0, im.width, y0 + nh))
    tmp = os.path.join(workdir, "_crop_" + os.path.splitext(os.path.basename(path))[0] + ".png")
    im.save(tmp)
    _, rid = slide.part.get_or_add_image_part(tmp)
    sp._element.find(".//" + qn("a:blip")).set(qn("r:embed"), rid)
    os.remove(tmp)

def copy_chart_part(slide_part, src):
    """A chart part of its own (with its own workbook) for a cloned slide, so filling one chart never changes another."""
    pkg = slide_part.package
    part = ChartPart.load(pkg.next_partname(ChartPart.partname_template), src.content_type, pkg, src.blob)
    for r in src.rels.values():
        if r.reltype == RT.PACKAGE:
            xl = EmbeddedXlsxPart.new(r.target_part.blob, pkg)
            ext = part._element.find(qn("c:externalData"))
            if ext is not None:
                ext.set(qn("r:id"), part.relate_to(xl, RT.PACKAGE))
    return part

def clone_slide(prs, src):
    new = prs.slides.add_slide(src.slide_layout)
    for ph in list(new.placeholders):
        ph._element.getparent().remove(ph._element)
    rid_map = {}
    for rel in src.part.rels.values():
        if "image" in rel.reltype:
            rid_map[rel.rId] = new.part.relate_to(rel.target_part, rel.reltype)
        elif rel.reltype == RT.CHART:
            rid_map[rel.rId] = new.part.relate_to(copy_chart_part(new.part, rel.target_part), RT.CHART)
    for el in src.shapes._spTree.iterchildren():
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        c = copy.deepcopy(el)
        for node in c.iter():
            for att in (qn("r:embed"), qn("r:id")):
                if node.get(att) in rid_map:
                    node.set(att, rid_map[node.get(att)])
        new.shapes._spTree.append(c)
    return new

# ---------- tables, charts and tones (finance slides 33-40) ----------
TEAL, TEAL4, GREY, GREY4, BAR, WARM, WARM_T, BG = "1A6872", "2CA0AB", "6D6C6B", "A9A8A7", "D8D7D5", "F19945", "B64C1A", "F5F3F1"
PALETTE = [TEAL, BAR, GREY4, TEAL4, GREY, "262524"]
TONES = {"good": ("1A6872", 10, TEAL), "bad": ("F19945", 16, WARM_T), "neutral": ("F5F3F1", None, GREY)}

def _set_run_colour(rpr, colour):
    for f in rpr.findall(qn("a:solidFill")):
        rpr.remove(f)
    fill = etree.SubElement(rpr, qn("a:solidFill")); etree.SubElement(fill, qn("a:srgbClr")).set("val", colour)
    # solidFill must come before latin/ea/cs
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is not None:
            rpr.remove(el); rpr.append(el)

def set_tone(sp, tone):
    fill_hex, alpha, text_hex = TONES[tone]
    sppr = sp._element.spPr
    for f in sppr.findall(qn("a:solidFill")):
        clr = f.find(qn("a:srgbClr")); clr.set("val", fill_hex)
        for a in clr.findall(qn("a:alpha")):
            clr.remove(a)
        if alpha:
            etree.SubElement(clr, qn("a:alpha")).set("val", str(alpha * 1000))
    for r in sp.text_frame._txBody.iter(qn("a:rPr")):
        _set_run_colour(r, text_hex)

def _cell_text(tc, text, medium=None, colour=None, fill=None):
    body = tc.find(qn("a:txBody"))
    paras = body.findall(qn("a:p"))
    ppr = paras[0].find(qn("a:pPr"))
    r0 = body.find(".//" + qn("a:r"))
    rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None else etree.Element(qn("a:rPr"))
    for p in paras:
        body.remove(p)
    p = etree.SubElement(body, qn("a:p"))
    if ppr is not None:
        p.append(copy.deepcopy(ppr))
    if colour:
        _set_run_colour(rpr, colour)
    if medium is not None:
        face = "+mj-lt" if medium else "+mn-lt"
        for tag in ("a:latin", "a:ea", "a:cs"):
            el = rpr.find(qn(tag))
            if el is not None:
                el.set("typeface", face)
    r = etree.SubElement(p, qn("a:r")); r.append(rpr)
    etree.SubElement(r, qn("a:t")).text = text
    if fill is not None:
        tcpr = tc.find(qn("a:tcPr"))
        for f in tcpr.findall(qn("a:solidFill")) + tcpr.findall(qn("a:noFill")):
            tcpr.remove(f)
        if fill:
            sf = etree.SubElement(tcpr, qn("a:solidFill")); etree.SubElement(sf, qn("a:srgbClr")).set("val", fill)
        else:
            etree.SubElement(tcpr, qn("a:noFill"))

def _bottom_line(tr, on):
    for tc in tr.findall(qn("a:tc")):
        tcpr = tc.find(qn("a:tcPr"))
        lnb = tcpr.find(qn("a:lnB"))
        if lnb is None:
            continue
        for c in list(lnb):
            lnb.remove(c)
        if on:
            lnb.set("w", str(int(1.5 * PX)))
            sf = etree.SubElement(lnb, qn("a:solidFill")); etree.SubElement(sf, qn("a:srgbClr")).set("val", "E6E5E3")
        else:
            lnb.set("w", "0"); etree.SubElement(lnb, qn("a:noFill"))
    # keep schema order in tcPr: lnL lnR lnT lnB ... fill
    for tc in tr.findall(qn("a:tc")):
        tcpr = tc.find(qn("a:tcPr"))
        fills = tcpr.findall(qn("a:solidFill")) + tcpr.findall(qn("a:noFill"))
        for f in fills:
            tcpr.remove(f); tcpr.append(f)

def _set_size(tc, size_px, margin_px):
    for rpr in tc.iter(qn("a:rPr"), qn("a:endParaRPr")):
        rpr.set("sz", str(int(round(size_px * 50))))
    tcpr = tc.find(qn("a:tcPr"))
    tcpr.set("marT", str(int(margin_px * PX))); tcpr.set("marB", str(int(margin_px * PX)))

def fill_table(gf, data):
    """data: [[header...], [row...], ...] or {"header": [...], "rows": [[...]], "total": true}.
    Prefix a cell with [good] or [bad] to colour it teal or orange (for variances and status)."""
    if isinstance(data, dict):
        header, rows, total = data["header"], data["rows"], data.get("total", False)
    else:
        header, rows, total = data[0], data[1:], False
    tbl = gf._element.find(".//" + qn("a:tbl"))
    trs = tbl.findall(qn("a:tr"))
    head_t, body_t = copy.deepcopy(trs[0]), copy.deepcopy(trs[1])
    lib_total = trs[-1].find(".//" + qn("a:tcPr") + "/" + qn("a:solidFill")) is not None
    total_t = copy.deepcopy(trs[-1]) if lib_total else None
    for tr in trs:
        tbl.remove(tr)
    n = len(header)
    grid = tbl.find(qn("a:tblGrid"))
    cols = grid.findall(qn("a:gridCol"))
    if len(cols) != n:
        width = sum(int(c.get("w")) for c in cols)
        for c in cols:
            grid.remove(c)
        first = int(width * max(0.22, min(0.4, 1.6 / (n + 0.6))))
        rest = (width - first) // max(1, n - 1)
        for i in range(n):
            etree.SubElement(grid, qn("a:gridCol")).set("w", str(first if i == 0 else rest))
    def fit(tr):
        tcs = tr.findall(qn("a:tc"))
        while len(tcs) < n:
            c = copy.deepcopy(tcs[-1]); tcs[-1].addnext(c); tcs.append(c)
        for c in tcs[n:]:
            tr.remove(c)
        return tr.findall(qn("a:tc"))
    H = gf.height / PX
    body_rows = len(rows)
    row_h = (H - 60) / max(1, body_rows)
    lib_size = 28
    r0 = body_t.find(".//" + qn("a:rPr"))
    if r0 is not None and r0.get("sz"):
        lib_size = int(r0.get("sz")) / 50
    size = min(lib_size, max(14, row_h * 0.42))
    if n > 5:
        size = min(size, max(14, lib_size - 2 * (n - 5)))
    margin = max(4, min(18, (row_h - size * 1.25) / 2))
    tr = copy.deepcopy(head_t); tbl.append(tr)
    for tc, t in zip(fit(tr), header):
        _cell_text(tc, str(t))
        _set_size(tc, min(22, size), 10)
    for i, row in enumerate(rows):
        last = i == len(rows) - 1
        is_total = total and last
        tr = copy.deepcopy(total_t if (is_total and total_t is not None) else body_t)
        tr.set("h", str(int(row_h * PX)))
        tbl.append(tr)
        for j, (tc, t) in enumerate(zip(fit(tr), [str(c) for c in row])):
            colour, medium = None, None
            if t.startswith("[good]"):
                t, colour, medium = t[6:], TEAL, True
            elif t.startswith("[bad]"):
                t, colour, medium = t[5:], WARM_T, True
            elif not is_total and j > 0:
                colour, medium = "1B1A19", False
            elif is_total:
                colour = "0B0A08"
            if is_total:
                medium = True
            _cell_text(tc, t, medium, colour, fill=BG if (is_total and total_t is None) else None)
            _set_size(tc, size, margin)
        nxt_total = total and i == len(rows) - 2
        _bottom_line(tr, not last and not nxt_total)
    if len(rows) > 14:
        print(f"WARNING: table “{gf.name}” has {len(rows)} rows; split it over two slides if it looks cramped.")

def _bridge(start, steps, end):
    cats, base, up, down, tot, run = [start[0]], [0], [0], [0], [start[1]], start[1]
    for label, v in steps:
        cats.append(label); base.append(round(run + min(0, v), 9)); up.append(max(0, v)); down.append(max(0, -v)); tot.append(0)
        run = round(run + v, 9)
    cats.append(end); base.append(0); up.append(0); down.append(0); tot.append(run)
    levels = [b + u + d for b, u, d in zip(base, up, down)][1:-1] + [start[1], run]
    return cats, {"Base": base, "Increase": up, "Decrease": down, "Total": tot}, min(levels), max(levels)

def _axis_floor(lo, hi):
    import math
    span = max(hi - lo, abs(hi) * 0.05, 1e-9)
    step = 10 ** math.floor(math.log10(span))
    f = math.floor((lo - span * 1.2) / step) * step
    return max(0, f) if lo >= 0 else f

def fill_chart(slide, gf, data):
    """Bar, column and bridge charts: replace the data, keep the Hive styling."""
    ch = gf.chart
    fmt = data.get("number_format")
    if "steps" in data:
        cats, series, lo, hi = _bridge(data["start"], data["steps"], data.get("end", "Closing"))
        cd = CategoryChartData(); cd.categories = cats
        for k, v in series.items():
            cd.add_series(k, v)
        ch.replace_data(cd)
        floor = _axis_floor(lo, hi)
        ch.value_axis.minimum_scale = floor
        plot = ch.plots[0]
        if fmt:
            for s, f in zip(list(plot.series)[1:], ['"+"' + fmt + ";;;", '"−"' + fmt + ";;;", fmt + ";;;"]):
                s.data_labels.number_format = f; s.data_labels.number_format_is_linked = False
        # A step too small to hold its label gets a dark label that can sit outside the bar.
        for i, (_, v) in enumerate(data["steps"], start=1):
            if v and abs(v) < (hi - floor) * 0.08:
                ser = list(plot.series)[1 if v > 0 else 2]
                dl = ser.points[i].data_label
                dl.font.color.rgb = RGBColor.from_string("0B0A08"); dl.font.size = ser.data_labels.font.size
                dl.position = XL_LABEL_POSITION.INSIDE_BASE
                dLbl = dl._dLbl
                if fmt is not None and dLbl is not None:
                    nf = dLbl.get_or_add_numFmt() if hasattr(dLbl, "get_or_add_numFmt") else None
                    if nf is not None:
                        nf.set("formatCode", ('"+"' if v > 0 else '"−"') + fmt + ";;;"); nf.set("sourceLinked", "0")
        note = next((sp for sp in slide.shapes if sp.name == "Axis note"), None)
        if note is not None:
            if floor:
                set_text(note, data.get("axis_note", f"Axis starts at {floor:g} to show the movements"))
            else:
                note._element.getparent().remove(note._element)
        return
    n_lib = len(list(ch.plots[0].series))
    cd = CategoryChartData(); cd.categories = data["categories"]
    for k, v in data["series"].items():
        cd.add_series(k, v)
    ch.replace_data(cd)
    for i, s in enumerate(ch.plots[0].series):
        if i >= n_lib:  # new series copy the last one's look; give each its own colour from the palette
            s.format.fill.solid(); s.format.fill.fore_color.rgb = RGBColor.from_string(PALETTE[i % len(PALETTE)])
            s.data_labels.show_value = True
            s.data_labels.font.size = ch.plots[0].series[0].data_labels.font.size
        if fmt:
            s.data_labels.number_format = fmt; s.data_labels.number_format_is_linked = False
    if "axis_min" in data:  # start the axis higher so small differences show; say so in the paragraph
        ch.value_axis.minimum_scale = data["axis_min"]
    elif ch.value_axis.minimum_scale is not None:
        ch.value_axis.minimum_scale = None

def leftover_examples(src, s, item, pos):
    """Finance slides hold made-up example figures. Flag any that survive into the new deck."""
    if "Finance" not in (src._element.cSld.get("name") or ""):
        return []
    sample = {shape_text(sp) for sp in src.shapes if shape_text(sp)} - {"Finance"}
    out = [f"slide {pos}: “{t[:60]}” is unchanged from the library example. Replace it, unless it really is your own text or figure."
           for t in (shape_text(sp) for sp in s.shapes) if t and t in sample]
    filled = set(item.get("table", {})) | set(item.get("chart", {}))
    out += [f"slide {pos}: “{sp.name}” still holds the library's example figures. Fill it with your data or delete it."
            for sp in s.shapes if (getattr(sp, "has_table", False) or getattr(sp, "has_chart", False)) and sp.name not in filled]
    return out


def build(spec_path):
    spec = json.load(open(spec_path, encoding="utf-8"))
    base = os.path.dirname(os.path.abspath(spec_path))
    prs = Presentation(LIBRARY)
    lib = list(prs.slides)
    n_lib, problems = len(lib), []
    for item in spec["slides"]:
        s = clone_slide(prs, lib[item["from"] - 1])
        for old, new in item.get("text", {}).items():
            hit = [sp for sp in s.shapes if shape_text(sp) and shape_text(sp).replace("⏎", " ") == old.replace("⏎", " ")]
            if not hit:
                problems.append(f"library slide {item['from']}: no text “{old}”")
            for sp in hit[:1]:
                set_text(sp, new)
        for name, path in item.get("image", {}).items():
            hit = [sp for sp in s.shapes if sp.name == name and sp.shape_type == 13]
            if not hit:
                problems.append(f"library slide {item['from']}: no image “{name}”")
            for sp in hit[:1]:
                set_image(s, sp, os.path.join(base, path), base)
        for name, data in item.get("table", {}).items():
            hit = [sp for sp in s.shapes if sp.name == name and sp.has_table]
            if not hit:
                problems.append(f"library slide {item['from']}: no table “{name}”")
            for sp in hit[:1]:
                fill_table(sp, data)
        for name, data in item.get("chart", {}).items():
            hit = [sp for sp in s.shapes if sp.name == name and sp.has_chart]
            if not hit:
                problems.append(f"library slide {item['from']}: no chart “{name}”")
            for sp in hit[:1]:
                fill_chart(s, sp, data)
        for text, tone in item.get("tone", {}).items():
            hit = [sp for sp in s.shapes if sp.name == "Chip" and shape_text(sp) == text]
            if not hit:
                problems.append(f"library slide {item['from']}: no chip “{text}” for tone")
            for sp in hit[:1]:
                set_tone(sp, tone)
        for target in item.get("delete", []):
            for sp in list(s.shapes):
                if sp.name == target or shape_text(sp) == target:
                    sp._element.getparent().remove(sp._element)
        if item.get("notes"):
            s.notes_slide.notes_text_frame.text = item["notes"]
        problems += leftover_examples(lib[item["from"] - 1], s, item, len(prs.slides) - n_lib)
    lst = prs.slides._sldIdLst
    for sldId in list(lst)[:n_lib]:
        prs.part.drop_rel(sldId.rId)
        lst.remove(sldId)
    out = os.path.join(base, spec.get("output", "Hive deck.pptx"))
    prs.save(out)
    for p in problems:
        print("WARNING:", p)
    print(f"Saved {out} ({len(spec['slides'])} slides). Now run: python hive_slides.py check \"{out}\"")
    return out

# ---------- checking ----------
def check(path):
    prs = Presentation(path)
    W = prs.slide_width / PX
    faults = []
    for n, s in enumerate(prs.slides, 1):
        for sp in s.shapes:
            t = shape_text(sp)
            if not t or sp.width is None:
                continue
            rpr = first_rpr(sp)
            wt, size, ls = run_style(rpr)
            if size < 10:           # footer, pills: fixed one-liners
                continue
            body = sp.text_frame._txBody
            wrap = body.find(qn("a:bodyPr")).get("wrap")
            x, w, h = sp.left / PX, sp.width / PX, sp.height / PX
            lnspc = body.find(".//" + qn("a:spcPts"))
            line_h = int(lnspc.get("val")) / 50 if lnspc is not None and lnspc.getparent().tag == qn("a:lnSpc") else size * 1.2
            total = 0
            for p in body.iterchildren(qn("a:p")):
                segs, cur = [], []
                for el in p.iterchildren():
                    if el.tag == qn("a:r"):
                        cur.append(el.findtext(qn("a:t")) or "")
                    elif el.tag == qn("a:br"):
                        segs.append("".join(cur)); cur = []
                segs.append("".join(cur))
                plines = []
                for seg in segs:
                    if wrap == "none":
                        plines.append(seg)
                        if text_width(seg, wt, size, ls) > w * (1.005 if EXACT else 1.03) + 2:
                            faults.append((n, "too long", f"“{seg[:45]}” does not fit its one-line slot"))
                    else:
                        plines += wrap_lines(seg, wt, size, ls, w) if text_width(seg, wt, size, ls) > w else [seg]
                total += len(plines)
                if len(plines) >= 2 and len(plines[-1].split()) == 1 and len(plines[-1]) > 1 and not plines[-1][0].isdigit():
                    faults.append((n, "lone word", f"“…{plines[-2][-30:]} / {plines[-1]}”"))
            if total * line_h > h + line_h * 0.5 and h > 0:
                faults.append((n, "overflow", f"“{t[:45]}” needs {total} lines, its box holds {max(1, round(h / line_h))}"))
            if x + w > W + 1 and n > 1:
                faults.append((n, "off slide", f"“{t[:45]}” runs past the right edge"))
    for n, kind, msg in faults:
        print(f"slide {n:2d}  {kind:9s} {msg}")
    print(f"{len(prs.slides)} slides, {len(faults)} faults" + ("" if faults else ". Ready."))
    return faults

def render(path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("LibreOffice is not installed here; rely on `check` and look at the deck in PowerPoint.")
        return
    fontdir = os.path.expanduser("~/.fonts"); os.makedirs(fontdir, exist_ok=True)
    for f in FONTS.values():
        shutil.copy(f, fontdir)
    subprocess.run(["fc-cache", "-f"], capture_output=True)
    out = os.path.splitext(path)[0] + "-preview"
    os.makedirs(out, exist_ok=True)
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", out, path], check=True, capture_output=True)
    pdf = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    try:
        import fitz
        for i, page in enumerate(fitz.open(pdf), 1):
            page.get_pixmap(matrix=fitz.Matrix(1, 1)).save(os.path.join(out, f"slide-{i:02d}.png"))
    except ImportError:
        subprocess.run(["pdftoppm", "-png", "-r", "60", pdf, os.path.join(out, "slide")], capture_output=True)
    print("Preview images in", out, "(LibreOffice sets type slightly differently from PowerPoint; trust `check` for line breaks.)")

def texts(n):
    s = list(Presentation(LIBRARY).slides)[n - 1]
    print(s._element.cSld.get("name"))
    for sp in s.shapes:
        t = shape_text(sp)
        if t:
            print(f"  text  [{sp.name}] ({len(t)} chars): {t}")
        elif sp.shape_type == 13:
            print(f"  image [{sp.name}]")
        elif sp.has_table:
            rows = [[c.text for c in r.cells] for r in sp.table.rows]
            print(f"  table [{sp.name}] {len(rows)} rows x {len(rows[0])} columns, header {rows[0]}")
        elif sp.has_chart:
            plot = sp.chart.plots[0]
            print(f"  chart [{sp.name}] categories {list(plot.categories)}, series {[x.name for x in plot.series]}")

if __name__ == "__main__":
    cmd, arg = sys.argv[1], sys.argv[2]
    if cmd == "build":
        check(build(arg))
    elif cmd == "check":
        sys.exit(1 if check(arg) else 0)
    elif cmd == "render":
        render(arg)
    elif cmd == "texts":
        texts(int(arg))
