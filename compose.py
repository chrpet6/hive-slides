"""Compose a new on-brand deck from the Hive slide library.

An agent never draws slides. It picks library slides, swaps their texts and images, and runs qa.py.

Spec (JSON):
{
  "output": "out/Acme pitch.pptx",
  "slides": [
    {"from": 1,  "text": {"Video experiences for the live events that bring people along": "Live events Acme’s 40,000 people trust"}},
    {"from": 12, "text": {"Global pharmaceutical company": "Global bank", "90%": "94%"}},
    {"from": 25},
    {"from": 13, "image": {"Portrait · Waseem Ahmad": "path/to/portrait.png"}, "delete": ["Role"]}
  ]
}
- "from": slide number in the library (see out/library-index.md).
- "text": exact current text of a shape → new text. Line breaks in the old text count as spaces.
  New text is broken into lines the way Figma would, with no lone word on the last line.
  Use ⏎ for a deliberate line break.
- "image": shape name → image file. The image is cropped to the shape, never stretched.
- "delete": shape names or exact texts to remove (for example an unused third card).
Run: .venv/bin/python compose.py spec.json   then   .venv/bin/python qa.py --file "<output>"
"""
import copy, json, os, sys
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

import build_deck as D

HERE = os.path.dirname(os.path.abspath(__file__))
LIBRARY = os.path.join(HERE, "out", "Hive slide library.pptx")
PX = 6350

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
    return "⏎".join(paras).strip()

def set_text(sp, new):
    """Replace the text, keep the first run's formatting, re-break lines like Figma."""
    body = sp.text_frame._txBody
    paras = list(body.iterchildren(qn("a:p")))
    p0 = paras[0]
    ppr = p0.find(qn("a:pPr"))
    r0 = p0.find(qn("a:r"))
    rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None else None
    for p in paras:
        body.remove(p)
    sz = int(rpr.get("sz", "2400")) / 50 if rpr is not None else 24
    spc = int(rpr.get("spc", "0")) / 50 if rpr is not None else 0
    latin = rpr.find(qn("a:latin")).get("typeface") if rpr is not None and rpr.find(qn("a:latin")) is not None else "+mn-lt"
    wt = "M" if latin == "+mj-lt" else "R"
    ls = spc + D.KERN_COMP * sz                     # undo the kerning compensation for measuring
    bodypr = sp.text_frame._txBody.find(qn("a:bodyPr"))
    wrap = bodypr.get("wrap")
    width = sp.width / PX / (1.04 if wrap != "none" else 1)
    if wrap == "none" and any(D.text_width(p, wt, sz, ls) > width + 1 for p in new.split("⏎")):
        print(f"WARNING “{new[:40]}” is longer than the one-line slot it replaces; it now wraps, check the slide")
        bodypr.set("wrap", "square"); sp.width = int(sp.width * 1.04); wrap = "square"
    for para in new.split("⏎"):
        lines = D.wrap_lines(para, wt, sz, ls, width).split(" ") if wrap != "none" else [para]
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

def set_image(slide, sp, path):
    """Swap a picture, cropped (object-fit: cover) to the shape's box."""
    im = Image.open(path)
    box_ratio = sp.width / sp.height
    img_ratio = im.width / im.height
    if img_ratio > box_ratio:   # too wide: crop left/right
        nw = int(im.height * box_ratio); x0 = (im.width - nw) // 2
        im = im.crop((x0, 0, x0 + nw, im.height))
    else:
        nh = int(im.width / box_ratio); y0 = (im.height - nh) // 2
        im = im.crop((0, y0, im.width, y0 + nh))
    tmp = os.path.join(HERE, "out", "_crop_" + os.path.basename(path) + ".png")
    im.save(tmp)
    _, rid = slide.part.get_or_add_image_part(tmp)
    sp._element.find(".//" + qn("a:blip")).set(qn("r:embed"), rid)

def clone_slide(prs, src):
    layout = src.slide_layout
    new = prs.slides.add_slide(layout)
    for ph in list(new.placeholders):
        ph._element.getparent().remove(ph._element)
    tree = new.shapes._spTree
    rid_map = {}
    for rel in src.part.rels.values():
        if "image" in rel.reltype:
            rid_map[rel.rId] = new.part.relate_to(rel.target_part, rel.reltype)
    for el in src.shapes._spTree.iterchildren():
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        c = copy.deepcopy(el)
        for blip in c.iter(qn("a:blip")):
            old = blip.get(qn("r:embed"))
            if old in rid_map:
                blip.set(qn("r:embed"), rid_map[old])
        tree.append(c)
    return new

def compose(spec):
    prs = Presentation(LIBRARY)
    lib = list(prs.slides)
    n_lib = len(lib)
    problems = []
    for item in spec["slides"]:
        s = clone_slide(prs, lib[item["from"] - 1])
        for old, new in item.get("text", {}).items():
            hit = [sp for sp in s.shapes if shape_text(sp) is not None and shape_text(sp).replace("⏎", " ") == old.replace("⏎", " ")]
            if not hit:
                problems.append(f"slide from {item['from']}: no text “{old}”")
            for sp in hit[:1]:
                set_text(sp, new)
        for name, path in item.get("image", {}).items():
            hit = [sp for sp in s.shapes if sp.name == name and sp.shape_type == 13]
            if not hit:
                problems.append(f"slide from {item['from']}: no image “{name}”")
            for sp in hit[:1]:
                set_image(s, sp, path)
        for target in item.get("delete", []):
            for sp in list(s.shapes):
                if sp.name == target or shape_text(sp) == target:
                    sp._element.getparent().remove(sp._element)
    # drop the library slides, keep the composed ones
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst)[:n_lib]:
        prs.part.drop_rel(sldId.rId)
        sldIdLst.remove(sldId)
    out = spec.get("output", os.path.join(HERE, "out", "composed.pptx"))
    prs.save(out)
    for p in problems:
        print("WARNING", p)
    print("saved", out, len(spec["slides"]), "slides")

if __name__ == "__main__":
    compose(json.load(open(sys.argv[1], encoding="utf-8")))
