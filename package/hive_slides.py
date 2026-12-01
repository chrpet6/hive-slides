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
   {"from": 17, "image": {"Photo · camera crew filming executive": "my-photo.jpg"}}
 ]}
"""
import copy, json, os, shutil, subprocess, sys
from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.oxml.ns import qn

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

def clone_slide(prs, src):
    new = prs.slides.add_slide(src.slide_layout)
    for ph in list(new.placeholders):
        ph._element.getparent().remove(ph._element)
    rid_map = {rel.rId: new.part.relate_to(rel.target_part, rel.reltype)
               for rel in src.part.rels.values() if "image" in rel.reltype}
    for el in src.shapes._spTree.iterchildren():
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        c = copy.deepcopy(el)
        for blip in c.iter(qn("a:blip")):
            if blip.get(qn("r:embed")) in rid_map:
                blip.set(qn("r:embed"), rid_map[blip.get(qn("r:embed"))])
        new.shapes._spTree.append(c)
    return new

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
        for target in item.get("delete", []):
            for sp in list(s.shapes):
                if sp.name == target or shape_text(sp) == target:
                    sp._element.getparent().remove(sp._element)
        if item.get("notes"):
            s.notes_slide.notes_text_frame.text = item["notes"]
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
