"""Build the Hive Master Deck 2026: template (.potx) and slide library (.pptx) from the Figma extraction.

Source: Figma "Hive Marketing", section "Company Deck · Stiltest v2 (DRAFT)" (node 1999:24834),
extracted to figma/slides_*.txt. Every text stays editable; photos, product screens, charts and
icons are images exported from the same Figma nodes (assets/nodes, assets/icons, assets/illustrations).

Units: Figma px on a 1920x1080 canvas. 1 px = 6350 EMU = 0.5 pt.
Run: .venv/bin/python build_deck.py
"""
import glob, io, os, re, zipfile
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Emu

import build_template as T  # theme + master helpers, token colours

HERE = os.path.dirname(os.path.abspath(__file__))
A = os.path.join(HERE, "assets")
OUT = os.path.join(HERE, "out")
PX = 6350
NSDECL = T.NSDECL
NS = T.NS

# ---------- parse the Figma extraction ----------
def parse():
    slides = []
    for f in sorted(glob.glob(os.path.join(HERE, "figma", "slides_*.txt"))):
        for line in open(f, encoding="utf-8"):
            line = line.rstrip("\n")
            if line.startswith("## "):
                m = re.match(r"## (\S+) (\d+) · (.*) bg=(\w+)", line)
                slides.append(dict(id=m[1], num=int(m[2]), name=m[3], bg=m[4], items=[]))
            elif line.strip():
                slides[-1]["items"].append(line)
    return sorted(slides, key=lambda s: s["num"])

def box(s):
    return [float(v) for v in s.split(",")]

# ---------- XML helpers ----------
def xfrm(x, y, w, h):
    return f'<a:xfrm><a:off x="{int(x*PX)}" y="{int(y*PX)}"/><a:ext cx="{int(w*PX)}" cy="{int(h*PX)}"/></a:xfrm>'

def clr(c):
    if "@" in c:
        c, a = c.split("@")
        return f'<a:srgbClr val="{c}"><a:alpha val="{int(a)*1000}"/></a:srgbClr>'
    return f'<a:srgbClr val="{c}"/>'

# Corners a little softer than Figma's (Stoffe, 9 Dec 2026: "aningen för mycket border radius").
RADIUS = {28: 20, 20: 14, 16: 10, 12: 8}

def geom(rad, w, h, ellipse=False):
    rad = RADIUS.get(round(rad), rad)
    if ellipse:
        return '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
    if rad <= 0:
        return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    adj = min(50000, int(rad / min(w, h) * 100000))
    return f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst></a:prstGeom>'

def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

class Slide:
    def __init__(self):
        self.shapes, self.images, self.nid = [], [], 10
        self.chips, self.native = [], []  # finance slides: chips and real tables/charts

    def _id(self):
        self.nid += 1
        return self.nid

    def rect(self, b, fill=None, stroke=None, sw=0, rad=0, ellipse=False, name="Shape"):
        x, y, w, h = b
        fl = f'<a:solidFill>{clr(fill)}</a:solidFill>' if fill else '<a:noFill/>'
        ln = f'<a:ln w="{int(sw*PX)}"><a:solidFill>{clr(stroke)}</a:solidFill></a:ln>' if stroke else '<a:ln><a:noFill/></a:ln>'
        self.shapes.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{self._id()}" name="{esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                           f'<p:spPr>{xfrm(x,y,w,h)}{geom(rad,w,h,ellipse)}{fl}{ln}</p:spPr>'
                           '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')

    def image(self, path, b, name="Image", rad=0):
        x, y, w, h = b
        rid = f"__IMG{len(self.images)}__"
        self.images.append(path)
        self.shapes.append(f'<p:pic><p:nvPicPr><p:cNvPr id="{self._id()}" name="{esc(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                           f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                           f'<p:spPr>{xfrm(x,y,w,h)}{geom(rad,w,h)}</p:spPr></p:pic>')

    def text(self, b, align, segs, name="Text", title=False):
        """segs: list of (weight, size_px, colour, lineheight_px|'a', tracking_px, text)."""
        x, y, w, h = b
        lh0 = segs[0][3]
        one_line = lh0 != "a" and h < float(lh0) * 1.5 and "⏎" not in "".join(s[5] for s in segs)
        if lh0 == "a" and h < segs[0][1] * 1.6:
            one_line = True
        algn = {"L": "l", "C": "ctr", "R": "r", "J": "just"}[align[0]]
        anchor = {"T": "t", "C": "ctr", "B": "b"}[align[1]]
        lnspc = f'<a:lnSpc><a:spcPts val="{int(round(float(lh0)*50))}"/></a:lnSpc>' if lh0 != "a" else '<a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'
        if not one_line and len(segs) == 1:
            wt, sz, c, lh, ls, txt = segs[0]
            txt = "⏎".join(wrap_lines(p, wt, sz, float(ls), w) for p in txt.split("⏎"))
            segs = [(wt, sz, c, lh, ls, txt)]
        paras, cur = [], []
        for (wt, sz, c, lh, ls, txt) in segs:
            parts = txt.split("⏎")
            for i, part in enumerate(parts):
                if i > 0:
                    paras.append(cur); cur = []
                if part:
                    font = "+mj-lt" if wt == "M" else "+mn-lt"
                    # PowerPoint for Mac does not apply Geist's GPOS kerning; a hair of extra tracking
                    # (1 % of the size) brings line lengths back to what Figma shows.
                    track = float(ls) - KERN_COMP * sz
                    spc = f' spc="{int(round(track*50))}"' if track else ""
                    rpr = (f'<a:rPr lang="en-US" sz="{int(round(sz*50))}" b="0" kern="100"{spc} dirty="0"><a:solidFill>{clr(c)}</a:solidFill>'
                           f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/><a:cs typeface="{font}"/></a:rPr>')
                    for j, ln in enumerate(part.split("\u2028")):
                        if j:
                            cur.append(f'<a:br>{rpr}</a:br>')
                        cur.append(f'<a:r>{rpr}<a:t>{esc(ln)}</a:t></a:r>')
        paras.append(cur)
        body = "".join(f'<a:p><a:pPr algn="{algn}">{lnspc}<a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/></a:pPr>{"".join(p)}</a:p>' for p in paras)
        body = body.replace(" ", '</a:t></a:r><a:br/><a:r><a:rPr lang="en-US"/><a:t>')
        wrap = "none" if one_line else "square"
        # Lines are broken explicitly (wrap_lines); the extra width only stops PowerPoint from breaking them again.
        if not one_line:
            w = w * 1.04
        if align[0] == "R" and one_line:
            x = x  # keep right edge
        nv = '<p:nvPr><p:ph type="title"/></p:nvPr>' if title else '<p:nvPr/>'
        lock = '<a:spLocks noGrp="1"/>' if title else ''
        txbox = '' if title else ' txBox="1"'
        self.shapes.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{self._id()}" name="{esc(name)}"/><p:cNvSpPr{txbox}>{lock}</p:cNvSpPr>{nv}</p:nvSpPr>'
                           f'<p:spPr>{xfrm(x,y,w,h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                           f'<p:txBody><a:bodyPr wrap="{wrap}" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr>'
                           f'<a:lstStyle/>{body}</p:txBody></p:sp>')


# ---------- line breaking that matches Figma ----------
import uharfbuzz as hb
_FONTS = {}
def _font(wt):
    if wt not in _FONTS:
        f = "Geist-Medium.ttf" if wt == "M" else "Geist-Regular.ttf"
        path = next(p for p in (os.path.expanduser("~/Library/Fonts/" + f), "/Library/Fonts/" + f) if os.path.exists(p))
        face = hb.Face(hb.Blob.from_file_path(path))
        _FONTS[wt] = (hb.Font(face), face.upem)
    return _FONTS[wt]

def text_width(s, wt, sz, ls):
    """Advance width in px with kerning, the way Figma and PowerPoint (kern on) set it."""
    font, upem = _font(wt)
    buf = hb.Buffer(); buf.add_str(s); buf.guess_segment_properties()
    hb.shape(font, buf, {"kern": True, "liga": True})
    return sum(p.x_advance for p in buf.glyph_positions) / upem * sz + ls * len(s)

def wrap_lines(text, wt, sz, ls, width):
    """Greedy wrap at the Figma box width, then pull a word down so no line ends a block as a lone word."""
    words, lines = text.split(" "), []
    for w_ in words:
        if lines and text_width(lines[-1] + " " + w_, wt, sz, ls) <= width + 0.5:
            lines[-1] += " " + w_
        else:
            lines.append(w_)
    # no lone word on the last line: move words down from the line above while they fit
    while len(lines) >= 2 and " " not in lines[-1]:
        prev = lines[-2].rsplit(" ", 1)
        if len(prev) < 2 or text_width(prev[1] + " " + lines[-1], wt, sz, ls) > width * 1.02:
            break
        lines[-2], lines[-1] = prev[0], prev[1] + " " + lines[-1]
    return "\u2028".join(lines)

KERN_COMP = 0.010

# ---------- image lookup ----------
NODE_ALIAS = {
    # identical check marks share one export
    **{k: "2066-3616" for k in ["2066-3619", "2091-3633", "2091-3638", "2091-3643", "2091-3648", "2091-3653", "2091-3658", "2091-3663"]},
    **{k: "2135-23458" for k in ["2135-23462", "2135-23466"]},
    "2117-21872": "2117-21848", "2117-21865": "2117-21853",
}
LUCIDE = {"2333:2436": "gauge", "2333:2439": "network", "2333:2445": "sliders-horizontal", "2333:2455": "radio",
          "2333:2461": "activity", "2333:2463": "chart-column", "2333:2468": "users"}
RENDER_BOX = {"2031:24896": (159, 569, 468, 337), "2031:25169": (726, 569, 468, 337), "2031:25584": (1293, 569, 468, 337),
              "2070:4424": (960, 70, 960, 966)}

def image_for(node_id, name):
    if name == "Gradient":
        return os.path.join(A, "cover-gradient.png")
    if name == "Logo":
        return os.path.join(A, "wordmark-light.png")
    if node_id in LUCIDE:
        return os.path.join(A, "icons", LUCIDE[node_id] + "-teal.png")
    if "Check" == name.strip() and node_id not in ("2135:23458", "2135:23462", "2135:23466"):
        return os.path.join(A, "nodes", "2138-23453.png")
    key = node_id.replace(":", "-")
    key = NODE_ALIAS.get(key, key)
    p = os.path.join(A, "nodes", key + ".png")
    if not os.path.exists(p):
        raise FileNotFoundError(f"no export for {node_id} {name}")
    return p

# ---------- sections for the footer breadcrumb ----------
_CRUMBS = dict(l.split(" ", 1) for l in open(os.path.join(HERE, "figma", "crumbs.txt"), encoding="utf-8").read().splitlines())
def section(num):
    """Breadcrumb text in the footer, as in Figma."""
    return _CRUMBS.get(str(num))

def build_slide(s):
    S = Slide()
    title_done = False
    for line in s["items"]:
        kind, rest = line[0], line[2:]
        if kind == "T":
            head, segtxt = rest.split(" :: ", 1)
            b, align, name = head.split(" ", 2)
            segs = []
            for seg in segtxt.split(" ¦ "):
                wt, sz, c, lh, ls, txt = seg.split("|", 5)
                segs.append((wt, float(sz), c, lh, ls, txt))
            is_title = name == "Title" and not title_done
            title_done = title_done or is_title
            S.text(box(b), align, segs, name=name.replace("_", " "), title=is_title)
        elif kind == "B":
            m = re.match(r"(\S+) f=(\S+) s=(\S+) r=(\d+)( E)? ?(.*)", rest)
            b, f, st, r, e, name = m.groups()
            stroke, sw = (None, 0) if st == "-" else (st.split("/")[0], float(st.split("/")[1]))
            S.rect(box(b), fill=None if f == "-" else f, stroke=stroke, sw=sw, rad=float(r), ellipse=bool(e), name=name or "Box")
        elif kind == "G":
            b, src, r, name = re.match(r"(\S+) (\S+) r=(\d+) (.*)", rest).groups()
            S.image(os.path.join(A, "teal-dawn.png"), box(b), name=name, rad=float(r))
        elif kind == "I":
            b, nid, name = rest.split(" ", 2)
            name = name.replace(" BG", "")
            if name == "Dot":
                S.rect(box(b), fill="D8D7D5", ellipse=True, name="Dot")
                continue
            bb = RENDER_BOX.get(nid, box(b))
            S.image(image_for(nid, name), bb, name=name)
    return S

# ---------- extra slides: icons, illustrations, components ----------
from render_icons import GROUPS

def text1(S, x, y, w, h, txt, wt="M", sz=28, c="1B1A19", lh="a", ls=0, align="LT", name="Text"):
    S.text((x, y, w, h), align, [(wt, sz, c, lh, ls, txt)], name=name)

def title_block(S, title, body=None):
    S.text((120, 96, 1598, 67), "LT", [("M", 64, "1B1A19", 67.2, -1.92, title)], name="Title", title=True)
    if body:
        text1(S, 120, 187, 1598, 40, body, "R", 28, "6D6C6B", 40, name="Body")

def icons_slide():
    S = Slide()
    title_block(S, "Icons", "Lucide, stroke 1.5 at 24 px. Teal on light, white on dark. Files: assets/icons/<name>-<teal|dark|white>.png")
    groups = list(GROUPS.items())[:8]
    cw, ch, gx, gy = 402, 300, 24, 24
    for gi, (g, names) in enumerate(groups):
        cx, cy = 120 + (gi % 4) * (cw + gx), 270 + (gi // 4) * (ch + gy)
        S.rect((cx, cy, cw, ch), fill="FFFFFF", stroke="E6E5E3", sw=1.5, rad=28, name=f"Card · {g}")
        text1(S, cx + 28, cy + 26, cw - 56, 30, g, "M", 22, "0B0A08", 28.6, name="Group")
        for i, n in enumerate(names.split()):
            ix, iy = cx + 28 + (i % 2) * 176, cy + 78 + (i // 2) * 52
            S.image(os.path.join(A, "icons", n + "-teal.png"), (ix, iy, 32, 32), name=f"Icon · {n}")
            label = n if len(n) <= 18 else n.replace("chart-no-axes-", "chart-no-axes-⏎")
            text1(S, ix + 42, iy + (8 if "⏎" not in label else 0), 132, 34, label, "R", 13, "6D6C6B", 16, name="Icon name")
    return S

ILLUS = [("fig1-0-hive-stack", "FIG 1.0 · Hive stack"), ("fig1-message-stack", "FIG 1 · Message stack"),
         ("fig2-quality-ladder", "FIG 2 · Quality ladder"), ("fig3-shared-delivery", "FIG 3 · Shared delivery")]
PLATES = [("plate-video-platforms", "Plate · Video platforms"), ("plate-hive", "Plate · Hive (glass)"), ("plate-network", "Plate · Network")]
CARDS = [("card-add-your-sites", "Add your sites"), ("card-shared-on-site", "Shared on site"), ("card-tune-per-site", "Tune per site"),
         ("card-site-and-limit", "Site and limit"), ("card-hive-tests-the-setup", "Hive tests the setup"), ("card-run-the-event", "Run the event")]

def illus_slide():
    S = Slide()
    title_block(S, "Illustrations", "Isometric line art, light mode. Honeycomb is Hive, dot grid is the network, screens are video platforms. Draft v0.1.")
    def card(x, y, w, h, f, label, ih):
        S.rect((x, y, w, h), fill="FFFFFF", stroke="E6E5E3", sw=1.5, rad=28, name=f"Card · {label}")
        im = Image.open(os.path.join(A, "illustrations", f + ".png"))
        iw = min(w - 48, (ih) * im.width / im.height); ihh = iw * im.height / im.width
        S.image(os.path.join(A, "illustrations", f + ".png"), (x + (w - iw) / 2, y + 24 + (ih - ihh) / 2, iw, ihh), name=f"Illustration · {label}")
        text1(S, x + 24, y + h - 44, w - 48, 24, label, "R", 16, "6D6C6B", 20.8, name="Label")
    for i, (f, label) in enumerate(ILLUS):
        card(120 + i * 426, 260, 402, 330, f, label, 250)
    for i, (f, label) in enumerate(PLATES):
        card(120 + i * 284, 614, 260, 289, f, label, 200)
    for i, (f, label) in enumerate(CARDS):
        x, y, w, h = 972 + (i % 3) * 284, 614 + (i // 3) * 145, 260, 121
        S.rect((x, y, w, h), fill="FFFFFF", stroke="E6E5E3", sw=1.5, rad=28, name=f"Card · {label}")
        S.image(os.path.join(A, "illustrations", f + ".png"), (x + 12, y + 14, 118, 93), name=f"Illustration · {label}")
        text1(S, x + 138, y + 36, w - 150, 50, label, "R", 16, "6D6C6B", 20.8, name="Label")
    return S

def components_slide():
    S = Slide()
    title_block(S, "Components and tokens", "Colours, type scale and the building blocks every slide is made of.")
    # colours
    sw = [("Grey/900", "0B0A08"), ("Grey/800", "1B1A19"), ("Grey/700", "262524"), ("Grey/500", "6D6C6B"), ("Grey/400", "A9A8A7"),
          ("Grey/200", "E6E5E3"), ("Grey/100", "F0EFEE"), ("Background", "FAFAFA"), ("Teal/600", "1A6872"), ("Teal/400", "2CA0AB"), ("Warm/500", "EB8939")]
    for i, (n, hx) in enumerate(sw):
        x = 120 + i * 153
        S.rect((x, 264, 137, 90), fill=hx, stroke="E6E5E3", sw=1.5, rad=16, name=f"Swatch · {n}")
        text1(S, x, 362, 137, 22, n, "M", 16, "1B1A19", 20.8, name="Token")
        text1(S, x, 386, 137, 22, "#" + hx, "R", 16, "6D6C6B", 20.8, name="Hex")
    # type scale
    ts = [("Title 64 Medium", "M", 64, 67.2, -1.92), ("Card title 32 Medium", "M", 32, 37.8, -0.64), ("Body 28 Regular", "R", 28, 40, 0), ("Card text 24 Regular", "R", 24, 33.6, 0), ("Footer 18 Regular", "R", 18, 23.4, 0)]
    y = 450
    for n, wt, sz, lh, ls in ts:
        text1(S, 120, y, 900, lh, n, wt, sz, "1B1A19" if wt == "M" else "6D6C6B", lh, ls, name="Type sample")
        y += lh + 18
    text1(S, 640, 470, 440, 200, "39%", "M", 220, "1A6872", 198, -8.8, name="Hero number")
    text1(S, 646, 680, 400, 24, "Hero number 220 Medium, Teal/600", "R", 18, "6D6C6B", 23.4, name="Hero label")
    # components column
    x0 = 1100
    S.rect((x0, 450, 340, 200), fill="FFFFFF", stroke="E6E5E3", sw=1.5, rad=28, name="Card")
    text1(S, x0 + 32, 482, 276, 38, "Card", "M", 32, "0B0A08", 37.8, -0.64, name="Card title")
    text1(S, x0 + 32, 530, 276, 68, "White, 1.5 px Grey/200 border, radius 20.", "R", 24, "6D6C6B", 33.6, name="Card text")
    S.rect((x0 + 364, 450, 336, 200), fill="262524", rad=28, name="Dark card bg")
    S.rect((x0 + 364, 450, 336, 200), fill="FFFFFF@5", stroke="FFFFFF@12", sw=1.5, rad=28, name="Card on dark")
    text1(S, x0 + 396, 482, 280, 38, "Card on dark", "M", 32, "FAF9F8", 37.8, -0.64, name="Card title")
    text1(S, x0 + 396, 530, 280, 68, "White 5 %, border white 12 %.", "R", 24, "A9A8A7", 33.6, name="Card text")
    # pills
    S.rect((x0, 690, 92, 39), fill="0B0A08", rad=999, name="Pill · active")
    text1(S, x0 + 18, 698, 56, 23, "Before", "M", 18, "FFFFFF", name="Pill text")
    S.rect((x0 + 100, 688, 95, 42), fill="FFFFFF", stroke="E6E5E3", sw=1.5, rad=999, name="Pill · inactive")
    text1(S, x0 + 120, 698, 56, 23, "During", "M", 18, "6D6C6B", name="Pill text")
    S.rect((x0 + 215, 690, 133, 36), fill="FFFFFF", stroke="E6E5E3", sw=1.5, rad=999, name="Tag pill")
    S.rect((x0 + 230, 703, 10, 10), fill="D8D7D5", ellipse=True, name="Dot")
    text1(S, x0 + 248, 697, 84, 21, "Hive Sense", "M", 16, "262524", name="Tag text")
    # checks
    S.image(os.path.join(A, "nodes", "2066-3616.png"), (x0, 770, 44, 44), name="Check · teal circle")
    text1(S, x0 + 60, 776, 280, 36, "Check in a teal circle", "M", 24, "0B0A08", 31.2, name="Check text")
    S.image(os.path.join(A, "nodes", "2138-23453.png"), (x0 + 364, 778, 28, 28), name="Check · plain")
    text1(S, x0 + 408, 776, 300, 36, "Plain check", "M", 24, "0B0A08", 31.2, name="Check text")
    S.rect((x0, 840, 360, 64), fill="1A6872", rad=20, name="Teal card sample")
    S.image(os.path.join(A, "nodes", "2117-21860.png"), (x0 + 20, 854, 36, 36), name="Check · on teal")
    text1(S, x0 + 72, 857, 280, 31, "Check on teal", "M", 24, "FFFFFF", 31.2, name="Check text")
    return S

# ---------- assemble ----------
def base_layouts():
    """Three layouts: Cover (no footer), Light and Dark (logo, section, slide number)."""
    Ls = []
    for code, name, bg, dark, footer in (("Cover", "Cover", "1A6872", False, False), ("Light", "Light", "lt2", False, True), ("Dark", "Dark", "262524", True, True)):
        L = T.Layout(code, name, bg=bg, dark=dark, footer=footer)
        L.code, L.name = name, "Hive"
        L.ph("title", 120, 96, 1598, 67, "Action title", st="title_dark" if dark else ("cover_title" if code == "Cover" else "title"))
        Ls.append(L)
    return Ls

def fix_line_spacing():
    """Exact point line spacing in the shared text styles (PowerPoint % is relative to the font, not the size)."""
    for st in T.S.values():
        st["lnpts"] = st["sz"] * st["ln"] / 100

def new_presentation():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(1920 * PX), Emu(1080 * PX)
    T.set_theme(prs)
    T.set_master(prs)
    T.replace_layouts(prs, base_layouts())
    prs.core_properties.title = "Hive Master Deck 2026"
    prs.core_properties.author = "Hive Streaming"
    return prs

def add_slide(prs, layout_name, S, section_name):
    layout = next(l for l in prs.slide_layouts if l.name.startswith(layout_name))
    slide = prs.slides.add_slide(layout)
    # drop the empty placeholders python-pptx copied; our own shapes carry the content
    for ph in list(slide.placeholders):
        if ph.placeholder_format.idx == 90 and section_name:
            ph.text_frame.text = section_name
            ph.name = "Section"
            continue
        ph._element.getparent().remove(ph._element)
    xml = "".join(S.shapes)
    for i, path in enumerate(S.images):
        _, rid = slide.part.get_or_add_image_part(path)
        xml = xml.replace(f"__IMG{i}__", rid)
    tree = slide.shapes._spTree
    for el in parse_xml(f'<p:spTree {NSDECL}>{xml}</p:spTree>'):
        tree.append(el)
    # section placeholder last in z-order is fine; keep it
    return slide

def align_card_titles(slide):
    """Card titles in one row share a bottom edge in Figma but not a height: a one-line title sits
    lower than its two-line neighbours. When a seller writes one-line titles everywhere, the row
    goes uneven. Give every title in the row the tallest box and anchor it to the bottom."""
    rows = {}
    for sp in slide.shapes:
        if sp.name == "Card title":
            rows.setdefault(round((sp.top + sp.height) / 25400), []).append(sp)  # bottom edge, 2 pt buckets
    for row in rows.values():
        if len(row) < 2 or len({sp.height for sp in row}) == 1:
            continue
        top, bottom = min(sp.top for sp in row), max(sp.top + sp.height for sp in row)
        for sp in row:
            sp.top, sp.height = top, bottom - top
            sp.text_frame._txBody.find(qn("a:bodyPr")).set("anchor", "b")

# ---------- embedded Geist ----------
# Without embedded fonts, PowerPoint on a machine without Geist (and Present in Teams) falls back
# to Calibri. PowerPoint stores embedded TrueType fonts as uncompressed Embedded OpenType (.fntdata).
# Geist is OFL with fsType 0, so embedding is allowed. Every deck built from the library inherits
# these font parts, because compose.py and hive_slides.py start from the library file.
FONTS = [("Geist", "Geist-Regular.ttf"), ("Geist Medium", "Geist-Medium.ttf")]

def eot(path):
    import struct
    from fontTools.ttLib import TTFont
    data = open(path, "rb").read()
    f = TTFont(path)
    os2 = f["OS/2"]
    p = os2.panose
    panose = bytes([p.bFamilyType, p.bSerifStyle, p.bWeight, p.bProportion, p.bContrast,
                    p.bStrokeVariation, p.bArmStyle, p.bLetterForm, p.bMidline, p.bXHeight])
    head = struct.pack("<LLLL10sBBLHHLLLLLLL4L", 0, len(data), 0x00020002, 0, panose, 1, os2.fsSelection & 1,
                       os2.usWeightClass, os2.fsType, 0x504C,
                       os2.ulUnicodeRange1, os2.ulUnicodeRange2, os2.ulUnicodeRange3, os2.ulUnicodeRange4,
                       os2.ulCodePageRange1, os2.ulCodePageRange2, f["head"].checkSumAdjustment, 0, 0, 0, 0)
    names = b""
    for nid in (1, 2, 5, 4):  # family, style, version, full name
        s = (f["name"].getDebugName(nid) or "").encode("utf-16-le")
        names += struct.pack("<HH", 0, len(s)) + s
    out = bytearray(head + names + struct.pack("<HHLLHHLL", 0, 0, 0, 0, 0, 0, 0, 0) + data)
    struct.pack_into("<L", out, 0, len(out))
    return bytes(out)

def embed_fonts(prs):
    from pptx.opc.package import Part
    pres = prs._element
    pres.set("embedTrueTypeFonts", "1")
    pres.set("saveSubsetFonts", "0")  # keep every glyph so people can type new text
    lst = parse_xml(f'<p:embeddedFontLst {NSDECL}/>')
    for i, (face, fname) in enumerate(FONTS, 1):
        part = Part(PackURI(f"/ppt/fonts/font{i}.fntdata"), "application/x-fontdata", prs.part.package,
                    eot(os.path.join(HERE, "package", "fonts", fname)))
        rid = prs.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font")
        lst.append(parse_xml(f'<p:embeddedFont {NSDECL}><p:font typeface="{face}" pitchFamily="2" charset="0"/>'
                             f'<p:regular r:id="{rid}"/></p:embeddedFont>'))
    # schema order: ... sldSz, notesSz, smartTags, embeddedFontLst, custShowLst, ..., defaultTextStyle
    anchor = pres.find(qn("p:notesSz"))
    anchor.addnext(lst)

def save_potx(prs, path):
    buf = io.BytesIO(); prs.save(buf); buf.seek(0)
    with zipfile.ZipFile(buf) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
            zout.writestr(item, data)

def build():
    prs = new_presentation()
    for s in parse():
        layout = "Cover" if s["num"] == 1 else ("Dark" if s["bg"] == "262524" else "Light")
        sl = add_slide(prs, layout, build_slide(s), section(s["num"]))
        align_card_titles(sl)
        sl._element.find('p:cSld', NS).set('name', f'{s["num"]:02d} · {s["name"]}')
    import finance_slides as F
    for num, name, make, _ in F.SLIDES:
        S = Slide(); make(S, text1)
        sl = add_slide(prs, "Light", S, "Finance")
        F.build_native(sl, S)
        sl._element.find('p:cSld', NS).set('name', f"{num:02d} · {name}")
    for name, S in (("41 · Icons", icons_slide()), ("42 · Illustrations", illus_slide()), ("43 · Components and tokens", components_slide())):
        sl = add_slide(prs, "Light", S, "Library")
        sl._element.find('p:cSld', NS).set('name', name)
    embed_fonts(prs)
    os.makedirs(OUT, exist_ok=True)
    prs.save(os.path.join(OUT, "Hive slide library.pptx"))
    save_potx(prs, os.path.join(OUT, "Hive Master Deck 2026.potx"))
    print("slides:", len(prs.slides))

if __name__ == "__main__":
    build()
