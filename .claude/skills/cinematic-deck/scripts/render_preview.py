#!/usr/bin/env python3
"""Render a .pptx to one contact-sheet image so the layout can be reviewed.

Usage:
    python render_preview.py deck.pptx [out.jpg]

Needs LibreOffice (soffice) and pdftoppm. Morph transitions are NOT played:
this checks static layout only (overlaps, overflow, crops, contrast).
"""
import glob
import os
import shutil
import subprocess
import sys
import tempfile

from PIL import Image


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    deck = os.path.abspath(sys.argv[1])
    out = os.path.abspath(sys.argv[2]) if len(sys.argv) > 2 else os.path.splitext(deck)[0] + "_preview.jpg"
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        sys.exit("LibreOffice introuvable : impossible de faire l'aperçu.")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, deck],
                       check=True, capture_output=True)
        pdf = glob.glob(os.path.join(tmp, "*.pdf"))[0]
        subprocess.run(["pdftoppm", "-jpeg", "-r", "45", pdf, os.path.join(tmp, "s")], check=True)
        pages = [Image.open(p) for p in sorted(glob.glob(os.path.join(tmp, "s-*.jpg")))]
        w, h = pages[0].size
        cols = 2
        rows = (len(pages) + cols - 1) // cols
        sheet = Image.new("RGB", (w * cols + 10 * (cols - 1), h * rows + 10 * (rows - 1)), "white")
        for i, pg in enumerate(pages):
            sheet.paste(pg, ((i % cols) * (w + 10), (i // cols) * (h + 10)))
        sheet.save(out, quality=85)
    print(f"Aperçu : {out} ({len(pages)} slides)")


if __name__ == "__main__":
    main()
