#!/usr/bin/env python3
"""Prepare hero images for a cinematic deck: split a collage, upscale small
images, remove the background and trim to the subject.

Usage:
    python prep_images.py INPUT OUTDIR [--rows N] [--cols N] [--names a,b,c] [--min-width 2400]

Examples:
    # one photo -> outdir/hero.png
    python prep_images.py car.jpg assets --names hero
    # collage of 3 photos stacked vertically -> front.png, side.png, rear.png
    python prep_images.py collage.png assets --rows 3 --names front,side,rear

Prints the resolution of each result and warns when the source is too small
for a sharp full-screen image.
"""
import argparse
import os
import sys

from PIL import Image, ImageFilter


def split(im, rows, cols):
    w, h = im.size
    cw, ch = w // cols, h // rows
    pad = 3  # skip the thin separators collages often have between tiles
    for r in range(rows):
        for c in range(cols):
            yield im.crop((c * cw + pad, r * ch + pad, (c + 1) * cw - pad, (r + 1) * ch - pad))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("outdir")
    ap.add_argument("--rows", type=int, default=1)
    ap.add_argument("--cols", type=int, default=1)
    ap.add_argument("--names", default="")
    ap.add_argument("--min-width", type=int, default=2400,
                    help="upscale tiles narrower than this (pixels)")
    ap.add_argument("--keep-background", action="store_true")
    a = ap.parse_args()

    im = Image.open(a.input).convert("RGB")
    tiles = list(split(im, a.rows, a.cols))
    names = [n for n in a.names.split(",") if n] or [f"img{i + 1}" for i in range(len(tiles))]
    if len(names) != len(tiles):
        sys.exit(f"{len(tiles)} images découpées mais {len(names)} noms donnés.")
    os.makedirs(a.outdir, exist_ok=True)

    session = None
    if not a.keep_background:
        try:
            from rembg import new_session, remove
        except ImportError:
            sys.exit('rembg manquant : pip install "rembg[cpu]"')
        session = new_session("isnet-general-use")

    for tile, name in zip(tiles, names):
        src_w = tile.width
        if tile.width < a.min_width:
            k = a.min_width / tile.width
            tile = tile.resize((a.min_width, round(tile.height * k)), Image.LANCZOS)
            tile = tile.filter(ImageFilter.UnsharpMask(radius=2, percent=80, threshold=2))
        if session:
            tile = remove(tile, session=session)
            tile = tile.crop(tile.getbbox())
        out = os.path.join(a.outdir, f"{name}.png")
        tile.save(out)
        warn = "  ⚠ source trop petite : rendu flou en plein écran" if src_w < 1200 else ""
        print(f"{out}  {tile.width}x{tile.height}  (source {src_w}px de large){warn}")


if __name__ == "__main__":
    main()
