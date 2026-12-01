"""Assemble the AI package (dist/hive-slides.zip) that sellers load into Claude or ChatGPT."""
import os, shutil, zipfile
HERE = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(HERE, "dist"); PKG = os.path.join(DIST, "hive-slides")
shutil.rmtree(PKG, ignore_errors=True); os.makedirs(PKG)
for f in ("SKILL.md", "hive_slides.py"):
    shutil.copy(os.path.join(HERE, "package", f), PKG)
shutil.copytree(os.path.join(HERE, "package", "fonts"), os.path.join(PKG, "fonts"))
shutil.copy(os.path.join(HERE, "out", "Hive slide library.pptx"), PKG)
shutil.copy(os.path.join(HERE, "out", "library-index.md"), PKG)
shutil.copytree(os.path.join(HERE, "assets", "icons"), os.path.join(PKG, "icons"))
shutil.copytree(os.path.join(HERE, "assets", "illustrations"), os.path.join(PKG, "illustrations"))
z = os.path.join(DIST, "hive-slides.zip")
with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
    for root, _, files in os.walk(PKG):
        for f in files:
            p = os.path.join(root, f)
            zf.write(p, os.path.relpath(p, DIST))
print("wrote", z, round(os.path.getsize(z) / 1e6, 1), "MB")
