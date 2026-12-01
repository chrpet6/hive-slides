"""Theme, master and layout helpers for the Hive template (used by build_deck.py).

Source of truth: Figma "Hive Marketing", section "Company Deck · Stiltest v2 (DRAFT)".
Coordinates are written in Figma px on a 1920x1080 canvas; 1 px = 6350 EMU, 1 px = 0.5 pt.

Usage: .venv/bin/python build_template.py   -> out/Hive Master Deck 2026.potx + out/Hive layout examples.pptx
"""
import copy, io, os, sys
from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Emu

HERE = os.path.dirname(os.path.abspath(__file__))
A = os.path.join(HERE, "assets")
OUT = os.path.join(HERE, "out")
PX = 6350
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
NSDECL = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (NS["a"], NS["r"], NS["p"])

# ---------- tokens ----------
THEME_COLORS = dict(dk1="1B1A19", lt1="FFFFFF", dk2="0B0A08", lt2="FAFAFA",
                    accent1="1A6872", accent2="2CA0AB", accent3="EB8939",
                    accent4="6D6C6B", accent5="A9A8A7", accent6="E6E5E3",
                    hlink="1A6872", folHlink="6D6C6B")
SCHEME = {"tx1": "dk1", "dk1": "dk1", "dk2": "dk2", "lt1": "lt1", "bg1": "lt1", "lt2": "lt2",
          "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
          "accent4": "accent4", "accent5": "accent5", "accent6": "accent6"}

def clr(c, alpha=None):
    a = f'<a:alpha val="{int(alpha*1000)}"/>' if alpha is not None else ""
    if c in SCHEME:
        return f'<a:schemeClr val="{c}">{a}</a:schemeClr>'
    return f'<a:srgbClr val="{c}">{a}</a:srgbClr>'

# text styles: size pt, font (mj = Geist Medium, mn = Geist), colour, line spacing %, tracking (pt*100)
S = {
    "cover_title": dict(sz=42, f="mj", c="lt1", ln=103, spc=-126),
    "cover_sub":   dict(sz=14, f="mn", c="lt1", ln=143),
    "title":       dict(sz=32, f="mj", c="dk1", ln=105, spc=-96),
    "title_dark":  dict(sz=32, f="mj", c="FAF9F8", ln=105, spc=-96),
    "subtitle":    dict(sz=14, f="mn", c="accent4", ln=143),
    "subtitle_dark": dict(sz=14, f="mn", c="accent5", ln=143),
    "hero":        dict(sz=110, f="mj", c="accent1", ln=92, spc=-440),
    "tile_num":    dict(sz=50, f="mj", c="accent1", ln=95, spc=-150),
    "score":       dict(sz=48, f="mj", c="dk1", ln=95, spc=-100),
    "seq_num":     dict(sz=24, f="mn", c="accent5", ln=100),
    "statement":   dict(sz=32, f="mj", c="dk1", ln=105, spc=-96),
    "quote":       dict(sz=27, f="mj", c="dk1", ln=120, spc=-54),
    "lead":        dict(sz=18, f="mj", c="dk1", ln=120, spc=-18),
    "caption":     dict(sz=16, f="mj", c="dk1", ln=130, spc=-16),
    "card_title":  dict(sz=16, f="mj", c="dk2", ln=118, spc=-32),
    "card_title_dark": dict(sz=16, f="mj", c="FAF9F8", ln=118, spc=-32),
    "card_title_inv": dict(sz=16, f="mj", c="lt1", ln=118, spc=-32),
    "name":        dict(sz=14, f="mj", c="dk2", ln=130),
    "role":        dict(sz=13, f="mn", c="accent4", ln=130),
    "check":       dict(sz=14, f="mj", c="dk2", ln=125, bullet=True, before=10),
    "check_sm":    dict(sz=11, f="mn", c="dk1", ln=130, bullet=True, before=4),
    "check_sm_inv": dict(sz=11, f="mn", c="lt1", ln=130, bullet=True, before=4),
    "list":        dict(sz=14, f="mn", c="dk1", ln=140, dot=True, before=6),
    "body":        dict(sz=12, f="mn", c="accent4", ln=140),
    "body_inv":    dict(sz=12, f="mn", c="lt1", ln=140, alpha=85),
    "small":       dict(sz=11, f="mn", c="accent4", ln=130),
    "small_dark":  dict(sz=11, f="mj", c="dk1", ln=125),
    "eyebrow":     dict(sz=11, f="mj", c="accent4", ln=130),
    "source":      dict(sz=8, f="mn", c="accent5", ln=130),
    "footer":      dict(sz=9, f="mn", c="accent5", ln=100, algn="r"),
    "pill":        dict(sz=9, f="mj", c="lt1", ln=100, algn="ctr"),
    "pill_off":    dict(sz=9, f="mj", c="accent4", ln=100, algn="ctr"),
}

def lvl_ppr(st, lvl=1):
    algn = st.get("algn", "l")
    bu = "<a:buNone/>"
    marl = 0
    if st.get("bullet"):
        marl = int(st["sz"] * 2.3 * 12700)
        bu = '<a:buClr><a:schemeClr val="dk1"/></a:buClr><a:buSzPct val="90000"/><a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="&#252;"/>'
    elif st.get("dot"):
        marl = int(st["sz"] * 1.4 * 12700)
        bu = '<a:buClr><a:schemeClr val="accent1"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>'
    ind = f' indent="-{marl}"' if marl else ' indent="0"'
    spc = f' spc="{st["spc"]}"' if "spc" in st else ""
    font = "+mj-lt" if st["f"] == "mj" else "+mn-lt"
    return (f'<a:lvl{lvl}pPr marL="{marl}"{ind} algn="{algn}">'
            f'<a:lnSpc><a:spcPts val="{int(round(st["sz"]*st["ln"]))}"/></a:lnSpc>'
            f'<a:spcBef><a:spcPts val="{int(st.get("before",0)*100)}"/></a:spcBef>{bu}'
            f'<a:defRPr sz="{int(st["sz"]*100)}" b="0"{spc}><a:solidFill>{clr(st["c"], st.get("alpha"))}</a:solidFill>'
            f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/><a:cs typeface="{font}"/></a:defRPr></a:lvl{lvl}pPr>')

def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

def geom(prst="rect", radius=None, w=None, h=None):
    av = "<a:avLst/>"
    if prst == "roundRect" and radius is not None:
        adj = min(50000, int(radius / min(w, h) * 100000))
        av = f'<a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst>'
    return f'<a:prstGeom prst="{prst}">{av}</a:prstGeom>'

def xfrm(x, y, w, h):
    return f'<a:xfrm><a:off x="{int(x*PX)}" y="{int(y*PX)}"/><a:ext cx="{int(w*PX)}" cy="{int(h*PX)}"/></a:xfrm>'


class Layout:
    """Collects shapes for one slide layout, in Figma px."""

    def __init__(self, code, name, bg="lt2", dark=False, footer=True):
        self.code, self.name, self.bg, self.dark = code, name, bg, dark
        self.shapes, self.images, self.nid, self.idx = [], [], 2, 10
        if footer:
            self.footer()

    def _id(self):
        self.nid += 1
        return self.nid

    # decorative shape (not a placeholder)
    def box(self, x, y, w, h, fill="lt1", line="E6E5E3", radius=28, alpha=None, line_alpha=None, prst="roundRect", name="Card"):
        ln = (f'<a:ln w="9525">{"<a:solidFill>"+clr(line, line_alpha)+"</a:solidFill>"}</a:ln>' if line else "<a:ln><a:noFill/></a:ln>")
        fl = f'<a:solidFill>{clr(fill, alpha)}</a:solidFill>' if fill else "<a:noFill/>"
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self._id()}" name="{name}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{xfrm(x,y,w,h)}{geom(prst, radius, w, h)}{fl}{ln}</p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')

    def text(self, x, y, w, h, txt, st, anchor="t", name="Text", field=None):
        run = (f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="{field}"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld>'
               if field else f'<a:r><a:rPr lang="en-US"/><a:t>{esc(txt)}</a:t></a:r>')
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self._id()}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{xfrm(x,y,w,h)}{geom()}<a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr>'
            f'<a:lstStyle>{lvl_ppr(S[st])}</a:lstStyle><a:p>{run}</a:p></p:txBody></p:sp>')

    def image(self, path, x, y, w, h, name="Image", prst="rect", radius=None):
        rid = f"__IMG{len(self.images)}__"
        self.images.append(path)
        self.shapes.append(
            f'<p:pic><p:nvPicPr><p:cNvPr id="{self._id()}" name="{name}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr userDrawn="1"/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr>{xfrm(x,y,w,h)}{geom(prst, radius, w, h)}</p:spPr></p:pic>')

    # placeholders
    def ph(self, kind, x, y, w, h, prompt, st=None, name=None, anchor="t", prst="rect", radius=None,
           fill=None, ins=0, numcol=None, idx=None):
        """kind: title | body | pic | chart | tbl"""
        if kind == "title":
            phx, nm = '<p:ph type="title"/>', name or "Title"
        else:
            if idx is None:
                self.idx += 1
                idx = self.idx
            typ = {"body": 'type="body" ', "pic": 'type="pic" ', "chart": 'type="chart" ', "tbl": 'type="tbl" '}[kind]
            phx, nm = f'<p:ph {typ}sz="quarter" idx="{idx}"/>', name or kind.capitalize()
        fl = f'<a:solidFill>{clr(fill)}</a:solidFill>' if fill else ""
        st = S[st or "body"]
        ic = int(ins * PX)
        nc = f' numCol="{numcol}" spcCol="{48*PX}"' if numcol else ""
        lst = lvl_ppr(st) + "".join(lvl_ppr(st, l) for l in (2, 3))
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self._id()}" name="{nm}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{phx}</p:nvPr></p:nvSpPr>'
            f'<p:spPr>{xfrm(x,y,w,h)}{geom(prst, radius, w, h)}{fl}</p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="{ic}" tIns="{ic}" rIns="{ic}" bIns="{ic}" anchor="{anchor}"{nc}><a:noAutofit/></a:bodyPr>'
            f'<a:lstStyle>{lst}</a:lstStyle>'
            + "".join(f'<a:p><a:r><a:rPr lang="en-US"/><a:t>{esc(t)}</a:t></a:r></a:p>' for t in prompt.split("\n"))
            + '</p:txBody></p:sp>')
        return idx

    def footer(self):
        logo = "wordmark-light.png" if self.dark else "wordmark-dark.png"
        self.image(os.path.join(A, logo), 120, 975, 195.4, 41.1, name="Hive logo")
        self.ph("body", 1100, 984, 659, 24, "Section", st="footer", name="Section", anchor="ctr", idx=90)
        self.text(1740, 984, 60, 24, "", "footer", anchor="ctr", name="Slide number", field="slidenum")

    def xml(self):
        bg = f'<p:bg><p:bgPr><a:solidFill>{clr(self.bg)}</a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        return (f'<p:sldLayout {NSDECL} preserve="1" userDrawn="1"><p:cSld name="{esc(self.code + " · " + self.name)}">{bg}<p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + "".join(self.shapes) +
                '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')


# ---------- the 20 layouts (see "📄 Hive slide layout catalog" in the vault) ----------
CARD_R = 28

def title(L, w=1680, st="title", h=140, y=96, prompt="Action title: the takeaway in one sentence"):
    L.ph("title", 120, y, w, h, prompt, st=st)

def subtitle(L, w=1680, y=260, st="subtitle", prompt="Subtitle: one line of context"):
    return L.ph("body", 120, y, w, 44, prompt, st=st, name="Subtitle")

def cards(n, y, h, x0=120, total=1680, gap=24):
    w = (total - gap * (n - 1)) / n
    return [(x0 + i * (w + gap), y, w, h) for i in range(n)]

def build_layouts():
    Ls = []

    # L01 Cover
    L = Layout("L01", "Cover", bg="1A6872", footer=False)
    L.image(os.path.join(A, "cover-gradient.png"), 0, 0, 1920, 1080, name="Background")
    L.image(os.path.join(A, "wordmark-light.png"), 120, 96, 284, 59.7, name="Hive logo")
    L.ph("title", 120, 290, 800, 370, "Cover title: the promise or the ask", st="cover_title", anchor="b")
    L.ph("body", 120, 700, 700, 160, "One or two sentences on what this deck is about.", st="cover_sub", name="Subtitle")
    L.ph("pic", 980, 140, 940, 800, "Product image", name="Product image")
    Ls.append(L)

    # L02 Hero number with photo
    L = Layout("L02", "Hero number with photo")
    title(L, w=780, h=210)
    L.ph("body", 120, 350, 700, 90, "One or two sentences that set up the number.", name="Body")
    L.ph("body", 120, 470, 800, 240, "39%", st="hero", name="Hero number", anchor="b")
    L.ph("body", 120, 730, 700, 80, "What the number means, in one line", st="caption", name="Caption")
    L.ph("body", 120, 860, 700, 36, "Source: name, year", st="source", name="Source", anchor="b")
    L.ph("pic", 1000, 96, 800, 807, "Photo", prst="roundRect", radius=CARD_R, name="Photo")
    Ls.append(L)

    # L03 Image with three benefits
    L = Layout("L03", "Image with three benefits")
    title(L)
    L.ph("pic", 120, 300, 1040, 603, "Image", prst="roundRect", radius=CARD_R, name="Image")
    for i, y in enumerate((330, 530, 730)):
        L.ph("pic", 1240, y, 48, 48, "Icon", name=f"Icon {i+1}")
        L.ph("body", 1320, y, 480, 44, f"Benefit {i+1}", st="card_title", name=f"Benefit {i+1}")
        L.ph("body", 1320, y + 52, 480, 100, "One sentence on what it gives the customer.", name=f"Benefit {i+1} text")
    Ls.append(L)

    # L04 Number with chart
    L = Layout("L04", "Number with chart")
    title(L, w=820)
    L.ph("body", 120, 440, 820, 240, "1 in 10", st="hero", name="Hero number", anchor="b")
    L.ph("body", 120, 700, 700, 120, "What the number means, in one or two lines", st="caption", name="Caption")
    L.ph("body", 120, 860, 760, 36, "Source: name, year", st="source", name="Source", anchor="b")
    L.ph("chart", 1000, 96, 800, 807, "Chart: highlight the value in focus in teal, the rest in grey", name="Chart")
    Ls.append(L)

    # L05 Three cards
    L = Layout("L05", "Three cards")
    title(L); subtitle(L)
    for i, (x, y, w, h) in enumerate(cards(3, 391, 512)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("pic", x + 44, y + 44, 120, 120, "Icon", name=f"Card {i+1} icon")
        L.ph("body", x + 44, y + 260, w - 88, 70, f"Card {i+1} title", st="card_title", name=f"Card {i+1} title", anchor="b")
        L.ph("body", x + 44, y + 340, w - 88, 128, "Two or three short lines that explain the point.", name=f"Card {i+1} text")
    Ls.append(L)

    # L06 Before, during, after
    L = Layout("L06", "Before, during, after")
    title(L); subtitle(L)
    for i, ((x, y, w, h), ph) in enumerate(zip(cards(3, 391, 512), ("Before", "During", "After"))):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("body", x + 32, y + 32, w - 64, 40, ph, st="card_title", name=f"{ph} label")
        L.ph("body", x + 32, y + 80, w - 64, 80, "What happens in this phase, in one line.", st="small", name=f"{ph} text")
        L.ph("pic", x + 32, y + 180, w - 64, 300, "Screenshot", prst="roundRect", radius=16, name=f"{ph} screenshot")
    Ls.append(L)

    # L07 Phase slide
    L = Layout("L07", "Phase slide")
    for i, (x, ph) in enumerate(((120, "Before"), (236, "During"), (352, "After"))):
        L.ph("body", x, 96, 104, 36, ph, st="pill_off", name=f"Pill {ph}", anchor="ctr", prst="roundRect", radius=18, fill="F0EFEE")
    title(L, y=160)
    L.box(120, 340, 780, 563, fill="lt1", radius=CARD_R, name="Panel")
    L.ph("pic", 150, 370, 720, 503, "Screenshot or list of the product in this phase", name="Panel content")
    L.ph("body", 980, 420, 820, 400, "First thing Hive does in this phase\nSecond thing\nThird thing", st="check", name="Checks", anchor="ctr")
    Ls.append(L)

    # L08 Logo wall
    L = Layout("L08", "Logo wall")
    title(L)
    for i, (x, y, w, h) in enumerate(cards(4, 280, 300) + cards(4, 604, 300)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("pic", x + 60, y + 90, w - 120, 120, "Cleared logo", name=f"Logo {i+1}")
    Ls.append(L)

    # L09 Two proof numbers
    L = Layout("L09", "Two proof numbers")
    title(L)
    for i, (x, y, w, h) in enumerate(cards(2, 312, 591)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("body", x + 56, y + 56, w - 112, 56, "Customer, anonymous unless cleared", st="lead", name=f"Customer {i+1}")
        L.ph("body", x + 56, y + 220, w - 112, 210, "90%", st="hero", name=f"Number {i+1}", anchor="b")
        L.ph("body", x + 56, y + 450, w - 112, 90, "What the number shows", st="caption", name=f"Caption {i+1}")
    Ls.append(L)

    # L10 Quote
    L = Layout("L10", "Quote")
    L.image(os.path.join(A, "teal-dawn.png"), 120, 130, 680, 680, name="Customer panel", prst="roundRect", radius=CARD_R)
    L.ph("pic", 240, 370, 440, 200, "Customer logo, white", name="Customer logo")
    L.ph("body", 912, 230, 888, 380, "“The quote, in the customer's own words.”", st="quote", name="Quote", anchor="b")
    L.ph("pic", 912, 660, 96, 96, "Photo", prst="ellipse", name="Portrait")
    L.ph("body", 1032, 668, 760, 40, "Name", st="name", name="Name")
    L.ph("body", 1032, 708, 760, 40, "Role, company", st="role", name="Role")
    Ls.append(L)

    # L11 Section opener
    L = Layout("L11", "Section opener")
    title(L, prompt="Section name"); subtitle(L)
    for i, (x, y, w, h) in enumerate(cards(4, 391, 512)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("body", x + 40, y + 40, 200, 60, f"0{i+1}", st="seq_num", name=f"Number {i+1}")
        L.ph("body", x + 40, y + 300, w - 80, 70, f"Topic {i+1}", st="card_title", name=f"Topic {i+1}", anchor="b")
        L.ph("body", x + 40, y + 380, w - 80, 90, "One line on what it covers", st="small", name=f"Topic {i+1} text")
    Ls.append(L)

    # L12 Statement with key figures
    L = Layout("L12", "Statement with key figures")
    L.ph("title", 120, 96, 760, 300, "A statement about the company or product", st="statement")
    L.ph("body", 120, 760, 700, 140, "Short description: what, for whom, where.", name="Description", anchor="b")
    for i, (x, y, w, h) in enumerate(cards(2, 96, 391, x0=1000, total=800) + cards(2, 511, 392, x0=1000, total=800)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("body", x + 32, y + 32, w - 64, 110, "17M+", st="tile_num", name=f"Figure {i+1}")
        L.ph("body", x + 32, y + h - 112, w - 64, 80, "What the figure counts", st="small", name=f"Figure {i+1} label", anchor="b")
    Ls.append(L)

    # L13 List with photo
    L = Layout("L13", "List with photo")
    title(L, w=820, h=220)
    L.ph("body", 120, 420, 820, 480, "Item\nItem\nItem\nItem\nItem\nItem", st="list", name="List", numcol=2)
    L.ph("pic", 1000, 96, 800, 807, "Photo", prst="roundRect", radius=CARD_R, name="Photo")
    Ls.append(L)

    # L14 Dark six-card grid
    L = Layout("L14", "Dark six-card grid", bg="262524", dark=True)
    title(L, st="title_dark"); subtitle(L, st="subtitle_dark", prompt="Certifications and proof, separated by ·")
    for i, (x, y, w, h) in enumerate(cards(3, 391, 244) + cards(3, 659, 244)):
        L.box(x, y, w, h, fill="FFFFFF", alpha=5, line="FFFFFF", line_alpha=12, radius=CARD_R)
        L.box(x + 40, y + 36, 80, 80, fill="FFFFFF", alpha=6, line="FFFFFF", line_alpha=14, radius=20, name="Icon box")
        L.ph("pic", x + 61, y + 57, 38, 38, "Icon", name=f"Icon {i+1}")
        L.ph("body", x + 40, y + h - 36 - 80, w - 80, 80, f"Control {i+1}", st="card_title_dark", name=f"Control {i+1}", anchor="b")
    Ls.append(L)

    # L15 Questions and answers
    L = Layout("L15", "Questions and answers")
    title(L, prompt="Questions we hear")
    for i, (x, y, w, h) in enumerate(cards(2, 280, 300) + cards(2, 604, 300)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("body", x + 40, y + 36, w - 80, 70, "“The question, as the customer asks it?”", st="small_dark", name=f"Question {i+1}")
        L.ph("body", x + 40, y + 120, w - 80, 150, "The answer in two or three sentences.", name=f"Answer {i+1}")
    Ls.append(L)

    # L16 Platform map
    L = Layout("L16", "Platform map")
    title(L); subtitle(L)
    for c, ((x, y, w, h), ph) in enumerate(zip(cards(3, 330, 573), ("Before", "During", "After"))):
        L.box(x, y, w, h, fill="F0EFEE", line=None, radius=CARD_R, name="Column")
        L.ph("body", x + 24, y + 24, 100, 34, ph, st="pill", name=f"{ph} pill", anchor="ctr", prst="roundRect", radius=17, fill="dk2")
        L.ph("body", x + 24, y + 70, w - 48, 70, "What this phase is for", st="small_dark", name=f"{ph} heading")
        tw, th = (w - 48 - 16) / 2, (h - 160 - 24 - 16) / 2
        for t in range(4):
            tx, ty = x + 24 + (t % 2) * (tw + 16), y + 160 + (t // 2) * (th + 16)
            L.box(tx, ty, tw, th, radius=16, name="Tile")
            L.ph("pic", tx + 20, ty + 20, 40, 40, "Icon", name=f"{ph} tile {t+1} icon")
            L.ph("body", tx + 20, ty + th - 80, tw - 40, 60, "Product name", st="small_dark", name=f"{ph} tile {t+1}", anchor="b")
    Ls.append(L)

    # L17 Flow with highlight
    L = Layout("L17", "Flow with highlight")
    title(L)
    for i, x in enumerate((120, 710, 1300)):
        hi = i == 1
        L.box(x, 300, 500, 603, fill="accent1" if hi else "lt1", line=None if hi else "E6E5E3", radius=CARD_R)
        L.ph("body", x + 40, 340, 420, 80, "Hive" if hi else ("What the customer has" if i == 0 else "Who it reaches"),
             st="card_title_inv" if hi else "card_title", name=f"Box {i+1} title")
        L.ph("body", x + 40, 450, 420, 220, "Two or three lines on this part.", st="body_inv" if hi else "body", name=f"Box {i+1} text")
        L.ph("body", x + 40, 800, 420, 60, "Key fact", st="check_sm_inv" if hi else "check_sm", name=f"Box {i+1} fact", anchor="b")
    for x in (620, 1210):
        L.text(x, 571, 90, 60, "→", "seq_num", anchor="ctr", name="Arrow")
    Ls.append(L)

    # L18 Three scores
    L = Layout("L18", "Three scores")
    title(L)
    for i, (x, y, w, h) in enumerate(cards(3, 280, 440)):
        L.box(x, y, w, h, radius=CARD_R)
        L.ph("body", x + 40, y + 40, w - 80, 44, f"Score {i+1}", st="card_title", name=f"Score {i+1} name")
        L.ph("body", x + 40, y + 92, w - 80, 70, "The question this score answers", st="small", name=f"Score {i+1} question")
        L.ph("body", x + 40, y + 250, w - 80, 110, "4.3 / 5", st="score", name=f"Score {i+1} value", anchor="b")
        L.ph("body", x, 760, w, 120, "What to take from it", st="check_sm", name=f"Score {i+1} takeaway")
    Ls.append(L)

    # L19 Product slide
    L = Layout("L19", "Product slide")
    L.ph("body", 120, 260, 104, 36, "Before", st="pill", name="Pill", anchor="ctr", prst="roundRect", radius=18, fill="dk2")
    L.ph("body", 240, 260, 660, 36, "Product · short description", st="eyebrow", name="Eyebrow", anchor="ctr")
    L.ph("title", 120, 320, 780, 220, "What the product lets the customer do", st="title", anchor="t")
    L.ph("body", 120, 580, 780, 200, "First outcome\nSecond outcome\nThird outcome", st="check", name="Checks")
    L.ph("body", 120, 800, 780, 100, "Optional customer quote, with name and role.", st="small", name="Quote", anchor="b")
    L.box(980, 96, 820, 807, fill="F0EFEE", line=None, radius=CARD_R, name="Panel")
    L.ph("pic", 1020, 180, 740, 640, "Product screenshot", name="Product screenshot")
    Ls.append(L)

    # L20 Number with logo grid
    L = Layout("L20", "Number with logo grid")
    title(L)
    L.box(120, 280, 820, 623, radius=CARD_R)
    L.ph("body", 176, 420, 708, 210, "30+", st="hero", name="Hero number", anchor="b")
    L.ph("body", 176, 660, 708, 180, "What the number counts, and why it matters", st="caption", name="Caption")
    L.box(980, 280, 820, 623, radius=CARD_R)
    cw, ch = (820 - 80 - 4 * 16) / 5, 120
    for i in range(10):
        cx, cy = 1020 + (i % 5) * (cw + 16), 320 + (i // 5) * (ch + 16)
        L.box(cx, cy, cw, ch, fill="lt2", radius=12, name="Logo cell")
        L.ph("pic", cx + 16, cy + 30, cw - 32, ch - 60, "Logo", name=f"Logo {i+1}")
    L.ph("body", 1020, 612, 140, 40, "and more", st="pill_off", name="More pill", anchor="ctr", prst="roundRect", radius=20, fill="F0EFEE")
    Ls.append(L)
    return Ls


# ---------- theme and master ----------
def set_theme(prs):
    tpart = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(tpart.blob)
    root.set("name", "Hive 2026")
    cs = root.find(".//a:clrScheme", NS)
    cs.set("name", "Hive 2026")
    for k, v in THEME_COLORS.items():
        el = cs.find(f"a:{k}", NS)
        for ch in list(el):
            el.remove(ch)
        etree.SubElement(el, f"{{{NS['a']}}}srgbClr", val=v)
    fs = root.find(".//a:fontScheme", NS)
    fs.set("name", "Hive 2026")
    for tag, face in (("majorFont", "Geist Medium"), ("minorFont", "Geist")):
        f = fs.find(f"a:{tag}", NS)
        for ch in list(f):
            f.remove(ch)
        etree.SubElement(f, f"{{{NS['a']}}}latin", typeface=face)
        etree.SubElement(f, f"{{{NS['a']}}}ea", typeface="")
        etree.SubElement(f, f"{{{NS['a']}}}cs", typeface="")
    tpart._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def set_master(prs):
    m = prs.slide_master
    el = m._element
    # background
    csld = el.find("p:cSld", NS)
    old = csld.find("p:bg", NS)
    if old is not None:
        csld.remove(old)
    csld.insert(0, etree.fromstring(f'<p:bg {NSDECL}><p:bgPr><a:solidFill><a:schemeClr val="bg2"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'))
    # placeholders: keep title + body, drop date/footer/slide number
    for sp in list(m.placeholders):
        t = sp.placeholder_format.type
        name = str(t)
        if "TITLE" in name:
            sp.left, sp.top, sp.width, sp.height = Emu(120 * PX), Emu(96 * PX), Emu(1680 * PX), Emu(140 * PX)
        elif "BODY" in name:
            sp.left, sp.top, sp.width, sp.height = Emu(120 * PX), Emu(300 * PX), Emu(1680 * PX), Emu(600 * PX)
        else:
            sp._element.getparent().remove(sp._element)
    # text styles
    tx = el.find("p:txStyles", NS)
    for ch in list(tx):
        tx.remove(ch)
    tx.append(etree.fromstring(f'<p:titleStyle {NSDECL}>{lvl_ppr(S["title"])}</p:titleStyle>'))
    body = "".join(lvl_ppr(S["check" if i == 1 else "body"], i) for i in range(1, 10))
    tx.append(etree.fromstring(f'<p:bodyStyle {NSDECL}>{body}</p:bodyStyle>'))
    tx.append(etree.fromstring(f'<p:otherStyle {NSDECL}><a:lvl1pPr><a:defRPr sz="1200"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle>'))


def replace_layouts(prs, layouts):
    mpart = prs.slide_master.part
    lst = prs.slide_master._element.find("p:sldLayoutIdLst", NS)
    for lid in list(lst):
        rid = lid.get(f"{{{NS['r']}}}id")
        mpart.drop_rel(rid) if hasattr(mpart, "drop_rel") else mpart.rels.pop(rid)
        lst.remove(lid)
    next_id = 2147483649
    for n, L in enumerate(layouts, 1):
        part = SlideLayoutPart(PackURI(f"/ppt/slideLayouts/slideLayout{n}.xml"),
                               "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
                               prs.part.package, etree.fromstring(L.xml()))
        part.relate_to(mpart, RT.SLIDE_MASTER)
        rid_layout = mpart.relate_to(part, RT.SLIDE_LAYOUT)
        xml = L.xml()
        for i, path in enumerate(L.images):
            _, rid = part.get_or_add_image_part(path)
            xml = xml.replace(f"__IMG{i}__", rid)
        from pptx.oxml import parse_xml
        part._element = parse_xml(xml.encode("utf-8"))
        lst.append(etree.fromstring(f'<p:sldLayoutId {NSDECL} id="{next_id + n}" r:id="{rid_layout}"/>'))


def new_template():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(1920 * PX), Emu(1080 * PX)
    set_theme(prs)
    set_master(prs)
    layouts = build_layouts()
    replace_layouts(prs, layouts)
    prs.core_properties.title = "Hive Master Deck 2026"
    prs.core_properties.author = "Hive Streaming"
    return prs


if __name__ == "__main__":
    # The 20 placeholder layouts this file used to write are replaced by the slide library.
    raise SystemExit("Run build_deck.py instead. This module only holds the theme, master and layout helpers.")
