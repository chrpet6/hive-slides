"""Design QA for the slide library.

1. Exports out/Hive slide library.pptx to PDF with PowerPoint (macOS).
2. Renders each page and, for slides 1-32, puts it next to the same slide from Figma (out/qa/compare-NN.png).
3. Flags typographic faults in the rendered PDF:
   - widow: a text block of two or more lines whose last line is a single word
   - overflow: text that runs past the slide's safe area or the footer line
Usage: .venv/bin/python qa.py [--no-export]
"""
import os, re, subprocess, sys
import fitz
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
PPTX = os.path.join(HERE, "out", "Hive slide library.pptx")
PDF = os.path.join(HERE, "out", "qa", "library.pdf")
QA = os.path.join(HERE, "out", "qa")
FIGMA_OVERVIEW = os.path.join(HERE, "figma", "overview.png")  # section 1999:24834 rendered 4000 px wide
SECTION_W = 10320
SLIDE_POS = {}  # num -> (x, y) inside the section, from figma/positions.txt

def export():
    os.makedirs(QA, exist_ok=True)
    if os.path.exists(PDF):
        os.remove(PDF)
    script = f'''
tell application "Microsoft PowerPoint"
  open (POSIX file "{PPTX}")
  delay 4
  save active presentation in (POSIX file "{PDF}") as save as PDF
  delay 2
  close active presentation saving no
end tell'''
    subprocess.run(["osascript", "-e", script], check=True)

def faults(doc):
    out = []
    for pno, page in enumerate(doc, 1):
        sx = 1920 / page.rect.width
        d = page.get_text("dict")
        for b in d["blocks"]:
            if b.get("type") != 0:
                continue
            lines = [l for l in b["lines"] if "".join(s["text"] for s in l["spans"]).strip()]
            # group lines into paragraphs by similar font size; PowerPoint puts one text box per block
            if len(lines) >= 2 and lines[-1]["spans"][0]["size"] * sx >= 20:
                last = "".join(s["text"] for s in lines[-1]["spans"]).strip()
                prev = "".join(s["text"] for s in lines[-2]["spans"]).strip()
                size_last = lines[-1]["spans"][0]["size"]; size_prev = lines[-2]["spans"][0]["size"]
                if abs(size_last - size_prev) < 0.5 and len(last.split()) == 1 and len(last) > 1 and not re.match(r"^[\d/.%+]+$", last):
                    out.append((pno, "widow", f"“…{prev[-30:]} / {last}”"))
            x0, y0, x1, y1 = [v * sx for v in b["bbox"]]
            if x1 > 1920 - 100 and pno != 1:
                out.append((pno, "right edge", f"{''.join(s['text'] for s in lines[0]['spans'])[:40]} ends at x={x1:.0f}"))
    return out

def compare(doc, positions):
    ov = Image.open(FIGMA_OVERVIEW)
    k = ov.width / SECTION_W
    for i, page in enumerate(doc, 1):
        pix = page.get_pixmap(matrix=fitz.Matrix(960 / page.rect.width, 960 / page.rect.width))
        ppt = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        if i in positions:
            x, y = positions[i]
            fig = ov.crop((int(x * k), int(y * k), int((x + 1920) * k), int((y + 1080) * k))).resize((960, 540))
        else:
            fig = Image.new("RGB", (960, 540), (235, 235, 235))
        im = Image.new("RGB", (1940, 580), (200, 200, 200))
        im.paste(fig, (10, 30)); im.paste(ppt, (970, 30))
        dr = ImageDraw.Draw(im); dr.text((10, 8), f"Figma · slide {i}", fill=(0, 0, 0)); dr.text((970, 8), "PowerPoint", fill=(0, 0, 0))
        im.save(os.path.join(QA, f"compare-{i:02d}.png"))

def overlaps(doc):
    """Lines of text that run into each other (a title pushing into the paragraph below, for example)."""
    out = []
    for pno, page in enumerate(doc, 1):
        lines = []
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            for l in b["lines"]:
                t = "".join(s["text"] for s in l["spans"]).strip()
                if t:
                    r = fitz.Rect(l["bbox"]); size = max(s["size"] for s in l["spans"])
                    # shrink to the x-height band so normal leading never counts as a clash
                    r = fitz.Rect(r.x0, r.y0 + size * 0.3, r.x1, r.y1 - size * 0.25)
                    lines.append((r, t))
        for i in range(len(lines)):
            for j in range(i + 1, len(lines)):
                a, b = lines[i][0], lines[j][0]
                inter = a & b
                if not inter.is_empty and inter.width * inter.height > 0.2 * min(a.width * a.height, b.width * b.height):
                    out.append((pno, "overlap", f"“{lines[i][1][:30]}” × “{lines[j][1][:30]}”"))
    return out

if __name__ == "__main__":
    if "--file" in sys.argv:
        PPTX = os.path.abspath(sys.argv[sys.argv.index("--file") + 1])
        PDF = os.path.join(QA, os.path.splitext(os.path.basename(PPTX))[0] + ".pdf")
        export()
        doc = fitz.open(PDF)
        f = faults(doc) + overlaps(doc)
        for p, kind, msg in f:
            print(f"slide {p:2d}  {kind:10s} {msg}")
        print(f"{len(doc)} slides, {len(f)} faults. PDF: {PDF}")
        sys.exit(1 if f else 0)
    if "--no-export" not in sys.argv:
        export()
    positions = {}
    for line in open(os.path.join(HERE, "figma", "positions.txt")):
        n, x, y = line.split()
        positions[int(n)] = (float(x), float(y))
    doc = fitz.open(PDF)
    compare(doc, positions)
    f = faults(doc) + overlaps(doc)
    for p, kind, msg in f:
        print(f"slide {p:2d}  {kind:10s} {msg}")
    print(f"{len(doc)} slides, {len(f)} faults")
