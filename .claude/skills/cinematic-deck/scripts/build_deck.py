#!/usr/bin/env python3
"""Build a cinematic PowerPoint deck with Morph transitions from a JSON spec.

Usage:
    python build_deck.py spec.json [--out path/to/deck.pptx]

Every recurring object (hero image, its floor reflection, title, kicker, accent
bar, glow, ghost word, progress bar, counter) keeps the same "!!name" on every
slide, so PowerPoint's Morph transition moves, scales and cross-fades it from
one slide to the next. See ../SKILL.md for the spec format.
"""
import json
import os
import sys

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"

SW, SH = 13.333, 7.5          # slide size, inches (16:9)
M = 0.75                      # outer margin
CONTENT_W = SW - 2 * M

DEFAULT_THEME = {
    "bg": "#070707",
    "accent": "#E10600",
    "text": "#F5F5F5",
    "muted": "#9A9A9A",
    "body": "#D2D2D2",
    "title_font": "Arial Black",
    "body_font": "Segoe UI",
    "reflection": True,
    "vignette": True,
    "glow": True,
}


# ---------------------------------------------------------------- helpers
def rgb(hexstr):
    h = hexstr.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def hex_tuple(hexstr):
    h = hexstr.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def fit_size(text, box_w_in, max_pt, min_pt=10, factor=0.68):
    """Largest font size (pt) so that one line of `text` fits in box_w_in.
    `factor` = average glyph width / font size (0.68 suits heavy display caps)."""
    longest = max((len(line) for line in text.split("\n")), default=1) or 1
    size = box_w_in * 72 / (longest * factor)
    return max(min_pt, min(max_pt, size))


class Assets:
    """Generates and caches derived images (reflections, glow, vignette)."""

    def __init__(self, base_dir, cache_dir, theme):
        self.base = base_dir
        self.cache = cache_dir
        self.theme = theme
        os.makedirs(cache_dir, exist_ok=True)

    def path(self, rel):
        p = rel if os.path.isabs(rel) else os.path.join(self.base, rel)
        if not os.path.exists(p):
            sys.exit(f"Image introuvable : {p}")
        return p

    def size(self, rel):
        with Image.open(self.path(rel)) as im:
            return im.size

    def reflection(self, rel):
        out = os.path.join(self.cache, "refl_" + os.path.basename(rel))
        if not os.path.exists(out):
            im = Image.open(self.path(rel)).convert("RGBA")
            w, h = im.size
            rh = int(h * 0.38)
            refl = im.transpose(Image.FLIP_TOP_BOTTOM).crop((0, 0, w, rh))
            # fade from 28% opacity at the wheels to 0 at the bottom
            ramp = (1 - np.linspace(0, 1, rh)) ** 2 * 0.28
            alpha = np.array(refl.getchannel("A"), dtype=np.float32) * ramp[:, None]
            refl.putalpha(Image.fromarray(alpha.astype(np.uint8)))
            refl = refl.filter(ImageFilter.GaussianBlur(2))
            refl.save(out)
        return out

    def glow(self):
        out = os.path.join(self.cache, "glow.png")
        if not os.path.exists(out):
            r, g, b = hex_tuple(self.theme["accent"])
            im = Image.new("RGBA", (1600, 1000), (0, 0, 0, 0))
            ImageDraw.Draw(im).ellipse((320, 300, 1280, 700), fill=(r, g, b, 165))
            im.filter(ImageFilter.GaussianBlur(170)).save(out)
        return out

    def vignette(self):
        out = os.path.join(self.cache, "vignette.png")
        if not os.path.exists(out):
            w, h = 1600, 900
            mask = Image.new("L", (w, h), 0)
            ImageDraw.Draw(mask).ellipse((-260, -200, w + 260, h + 200), fill=255)
            mask = mask.filter(ImageFilter.GaussianBlur(140))
            im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
            im.putalpha(Image.eval(mask, lambda v: int((255 - v) * 0.85)))
            im.save(out)
        return out


# ------------------------------------------------------------- deck class
class Deck:
    def __init__(self, spec, base_dir):
        self.spec = spec
        self.t = {**DEFAULT_THEME, **spec.get("theme", {})}
        out = spec.get("output", "deck.pptx")
        self.out = out if os.path.isabs(out) else os.path.join(base_dir, out)
        self.assets = Assets(base_dir, os.path.join(base_dir, ".deck_cache"), self.t)
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(SW), Inches(SH)
        self.n = len(spec["slides"])
        self.morph_ms = int(float(spec.get("morph_duration", 1.6)) * 1000)

    # --- primitives
    def _name(self, shape, name):
        shape.name = name
        return shape

    def text(self, s, name, x, y, w, h, paras, size, font=None, color=None, bold=False,
             align=PP_ALIGN.LEFT, spacing=None, line=None, alpha=None, anchor=MSO_ANCHOR.TOP):
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        self._name(tb, name)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, side, 0)
        paras = paras if isinstance(paras, list) else [paras]
        for i, ptxt in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            if line:
                p.line_spacing = line
            if i and line:
                p.space_before = Pt(size * 0.6)
            r = p.add_run()
            r.text = ptxt
            f = r.font
            f.size = Pt(size)
            f.name = font or self.t["body_font"]
            f.bold = bold
            f.color.rgb = color or rgb(self.t["text"])
            rpr = r._r.get_or_add_rPr()
            if spacing is not None:
                rpr.set("spc", str(int(spacing)))
            if alpha is not None:
                clr = rpr.find(f"{{{A}}}solidFill")[0]
                etree.SubElement(clr, f"{{{A}}}alpha").set("val", str(int(alpha)))
        return tb

    def rect(self, s, name, x, y, w, h, color, alpha=None):
        r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        self._name(r, name)
        r.fill.solid()
        r.fill.fore_color.rgb = color
        r.line.fill.background()
        r.shadow.inherit = False
        if alpha is not None:
            clr = r.fill._xPr.find(f".//{{{A}}}srgbClr")
            etree.SubElement(clr, f"{{{A}}}alpha").set("val", str(int(alpha)))
        return r

    def picture(self, s, name, path, x, y, w, h, flip=False, rot=0):
        pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
        self._name(pic, name)
        pic.rotation = rot
        if flip:
            pic._element.spPr.find(f"{{{A}}}xfrm").set("flipH", "1")
        return pic

    def morph(self, s):
        xml = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
            f'<p:transition xmlns:p="{P}" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
            f'spd="slow" p14:dur="{self.morph_ms}"><p159:morph option="byObject"/></p:transition>'
            '</mc:Choice><mc:Fallback>'
            f'<p:transition xmlns:p="{P}" spd="slow"><p:fade/></p:transition>'
            '</mc:Fallback></mc:AlternateContent>'
        )
        el = etree.fromstring(xml)
        sld = s._element
        anchor = sld.find(f"{{{P}}}clrMapOvr")
        (anchor if anchor is not None else sld.find(f"{{{P}}}cSld")).addnext(el)

    # --- shared layers
    def hero(self, s, sd, box, default_flip=False):
        """Place the hero image inside box=(x,y,w,h), keeping its ratio, plus reflection."""
        img = sd.get("image")
        if not img:
            return None
        x, y, w, h = box
        scale = float(sd.get("image_scale", 1.0))
        iw, ih = self.assets.size(img)
        ratio = ih / iw
        pw = min(w, h / ratio) * scale
        ph = pw * ratio
        dx, dy = sd.get("image_offset", [0, 0])
        px = x + (w - pw) / 2 + dx
        py = y + (h - ph) + dy            # sit on the bottom of the box (the "floor")
        flip = sd.get("flip", default_flip)
        rot = float(sd.get("rotate", 0))
        if self.t["glow"]:
            gw, gh = pw * 1.25, ph * 1.6
            self.picture(s, "!!glow", self.assets.glow(), px + (pw - gw) / 2, py + ph * 0.05 - gh * 0.25, gw, gh)
        if self.t["reflection"] and not rot:
            refl = self.assets.reflection(img)
            rw, rh = Image.open(refl).size
            self.picture(s, "!!reflection", refl, px, py + ph - ph * 0.02, pw, pw * rh / rw, flip=flip)
        return self.picture(s, "!!hero", self.assets.path(img), px, py, pw, ph, flip=flip, rot=rot)

    def ghost(self, s, sd, x, y, size=300):
        word = sd.get("ghost")
        if word:
            self.text(s, "!!ghost", x, y, SW + 2, 4.6, word, size, font=self.t["title_font"],
                      color=rgb(self.t["text"]), alpha=5500)

    def chrome(self, s, i):
        """Vignette, footer, counter and animated progress bar."""
        if self.t["vignette"]:
            self.picture(s, "vignette", self.assets.vignette(), 0, 0, SW, SH)
        footer = self.spec.get("footer")
        if footer:
            self.text(s, "!!footer", M, SH - 0.55, 7, 0.3, footer.upper(), 9,
                      color=rgb(self.t["muted"]), spacing=400)
        self.text(s, "!!counter", SW - M - 1.6, SH - 0.55, 1.6, 0.3, f"{i:02d} / {self.n:02d}", 9,
                  color=rgb(self.t["muted"]), spacing=300, align=PP_ALIGN.RIGHT)
        self.rect(s, "progress_track", 0, SH - 0.05, SW, 0.05, rgb(self.t["text"]), alpha=12000)
        self.rect(s, "!!progress", 0, SH - 0.05, SW * i / self.n, 0.05, rgb(self.t["accent"]))

    def kicker(self, s, txt, x, y, w, align=PP_ALIGN.LEFT, size=13):
        if txt:
            self.text(s, "!!kicker", x, y, w, 0.35, txt.upper(), size, color=rgb(self.t["accent"]),
                      bold=True, spacing=1200, align=align)

    def title(self, s, txt, x, y, w, max_pt, align=PP_ALIGN.LEFT, h=1.4):
        size = fit_size(txt, w, max_pt)
        self.text(s, "!!title", x, y, w, h, txt.upper(), size, font=self.t["title_font"],
                  spacing=-50, align=align, line=0.9)
        return size

    def bar(self, s, x, y, w):
        self.rect(s, "!!bar", x, y, w, 0.055, rgb(self.t["accent"]))

    def body(self, s, items, x, y, w, h, size=16):
        if items:
            items = items if isinstance(items, list) else [items]
            self.text(s, "body", x, y, w, h, items, size, color=rgb(self.t["body"]), line=1.25)

    # --- slide layouts
    def cover(self, s, sd):
        self.ghost(s, sd, M - 0.4, -0.9)
        self.hero(s, sd, (1.4, 2.75, SW - 2.8, 3.55))
        self.kicker(s, sd.get("kicker"), 0, 0.7, SW, align=PP_ALIGN.CENTER, size=14)
        self.title(s, sd["title"], M, 1.05, CONTENT_W, 66, align=PP_ALIGN.CENTER)
        self.bar(s, SW / 2 - 0.7, 2.25, 1.4)
        if sd.get("subtitle"):
            self.text(s, "subtitle", M, 2.4, CONTENT_W, 0.4, sd["subtitle"], 15,
                      color=rgb(self.t["muted"]), align=PP_ALIGN.CENTER)

    def split(self, s, sd):
        right = sd.get("image_side", "right") == "right"
        tx = M if right else SW / 2 + 0.35
        tw = SW / 2 - M - 0.35
        self.ghost(s, sd, -1.0 if right else 2.0, 3.0)
        self.hero(s, sd, (SW / 2 - 0.1, 1.5, SW / 2 + 0.05, 4.4) if right else (0.05, 1.5, SW / 2 + 0.05, 4.4))
        self.kicker(s, sd.get("kicker"), tx, 0.95, tw)
        self.title(s, sd["title"], tx, 1.35, tw, 44)
        self.bar(s, tx, 2.45, 0.9)
        self.body(s, sd.get("body"), tx, 2.8, tw, 3.6)

    def bignumber(self, s, sd):
        self.ghost(s, sd, 4.8, -0.6)
        self.hero(s, sd, (5.6, 2.0, 9.2, 4.6))
        self.kicker(s, sd.get("kicker"), M, 0.95, 5)
        num = f'{sd["number"]} {sd.get("unit", "")}'.strip()
        size = fit_size(num, 6.2, 120, factor=0.72)
        self.text(s, "!!title", M, 1.3, 7, 2.0, num.upper(), size, font=self.t["title_font"], spacing=-150)
        self.bar(s, M, 3.35, 2.4)
        self.body(s, sd.get("body"), M, 3.7, 4.9, 2.6, size=17)

    def stats(self, s, sd):
        self.ghost(s, sd, -0.6, 3.4)
        self.hero(s, sd, (3.2, 1.95, SW - 6.4, 2.65), default_flip=True)
        self.kicker(s, sd.get("kicker"), 0, 0.6, SW, align=PP_ALIGN.CENTER)
        self.title(s, sd["title"], M, 0.95, CONTENT_W, 38, align=PP_ALIGN.CENTER, h=0.9)
        self.bar(s, SW / 2 - 0.5, 1.75, 1.0)
        items = sd["stats"]
        n = len(items)
        cw = CONTENT_W / n
        for i, st in enumerate(items):
            x = M + i * cw
            vsize = fit_size(st["value"], cw - 0.4, 46, factor=0.72)
            self.text(s, f"stat_v{i}", x, 5.05, cw, 0.8, st["value"], vsize, font=self.t["title_font"],
                      color=rgb(self.t["accent"]), align=PP_ALIGN.CENTER)
            self.text(s, f"stat_l{i}", x, 5.85, cw, 0.4, st["label"].upper(), 11,
                      color=rgb(self.t["muted"]), align=PP_ALIGN.CENTER, spacing=200)
            if i:
                self.rect(s, f"stat_sep{i}", x, 5.15, 0.012, 1.0, rgb(self.t["text"]), alpha=20000)

    def features(self, s, sd):
        left = sd.get("image_side", "left") == "left"
        tx = SW / 2 + 0.55 if left else M
        tw = SW / 2 - M - 0.55
        self.ghost(s, sd, 0.2, -0.7)
        self.hero(s, sd, (0.3, 1.7, SW / 2 - 0.2, 4.3) if left else (SW / 2, 1.7, SW / 2 - 0.3, 4.3),
                  default_flip=left)
        self.kicker(s, sd.get("kicker"), tx, 0.95, tw)
        self.title(s, sd["title"], tx, 1.35, tw, 36)
        self.bar(s, tx, 2.3, 0.9)
        y = 2.7
        for i, item in enumerate(sd.get("items", [])):
            self.rect(s, f"feat_mark{i}", tx, y + 0.12, 0.18, 0.035, rgb(self.t["accent"]))
            self.text(s, f"feat{i}", tx + 0.35, y, tw - 0.35, 0.75, item, 15, color=rgb(self.t["body"]), line=1.15)
            y += 0.8

    def quote(self, s, sd):
        self.ghost(s, sd, 0.4, -0.6)
        self.kicker(s, sd.get("kicker"), 0, 1.6, SW, align=PP_ALIGN.CENTER)
        q = f'« {sd["quote"]} »'
        self.text(s, "!!title", 1.5, 2.1, SW - 3, 2.4, q, fit_size(q, (SW - 3) * 2.2, 40, factor=0.5),
                  font=self.t["title_font"], align=PP_ALIGN.CENTER, line=1.05)
        self.bar(s, SW / 2 - 0.45, 4.75, 0.9)
        if sd.get("author"):
            self.text(s, "author", 0, 4.95, SW, 0.4, sd["author"], 14, color=rgb(self.t["muted"]),
                      align=PP_ALIGN.CENTER, spacing=200)

    def closing(self, s, sd):
        self.ghost(s, sd, M - 0.4, -0.9)
        self.hero(s, sd, (1.0, 0.55, SW - 2.0, 4.25), default_flip=True)
        self.bar(s, SW / 2 - 1.5, 5.25, 3.0)
        self.kicker(s, sd.get("kicker"), 0, 5.45, SW, align=PP_ALIGN.CENTER, size=14)
        self.title(s, sd["title"], M, 5.8, CONTENT_W, 44, align=PP_ALIGN.CENTER, h=0.9)
        if sd.get("subtitle"):
            self.text(s, "subtitle", 0, 6.55, SW, 0.35, sd["subtitle"], 13, color=rgb(self.t["muted"]),
                      align=PP_ALIGN.CENTER)

    LAYOUTS = ("cover", "split", "bignumber", "stats", "features", "quote", "closing")

    def build(self):
        blank = self.prs.slide_layouts[6]
        for i, sd in enumerate(self.spec["slides"], start=1):
            kind = sd.get("type")
            if kind not in self.LAYOUTS:
                sys.exit(f"Slide {i} : type inconnu « {kind} ». Types possibles : {', '.join(self.LAYOUTS)}")
            s = self.prs.slides.add_slide(blank)
            fill = s.background.fill
            fill.solid()
            fill.fore_color.rgb = rgb(self.t["bg"])
            if i > 1:
                self.morph(s)
            getattr(self, kind)(s, sd)
            self.chrome(s, i)
            if sd.get("notes"):
                s.notes_slide.notes_text_frame.text = sd["notes"]
        os.makedirs(os.path.dirname(os.path.abspath(self.out)), exist_ok=True)
        self.prs.save(self.out)
        return self.out


def main():
    args = sys.argv[1:]
    if not args or len(args) not in (1, 3) or (len(args) == 3 and args[1] != "--out"):
        sys.exit(__doc__)
    spec_path = os.path.abspath(args[0])
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)
    if len(args) == 3:
        spec["output"] = os.path.abspath(args[2])
    out = Deck(spec, os.path.dirname(spec_path)).build()
    print(f"OK : {out}")


if __name__ == "__main__":
    main()
