# -*- coding: utf-8 -*-
r"""
generate_ppt.py  -  2. lépés: content.json -> tananyag.pptx

Elhelyezés:  TananyagKeszito\generate_ppt.py
Bemenet:     TananyagKeszito\output\content.json   (a nyelvet a "language" mezőből olvassa)
Kimenet:     TananyagKeszito\output\tananyag.pptx

Telepítés (egyszer):  pip install python-pptx

Minden diára automatikusan rajzol egy szerkeszthető ábrát (PowerPoint alakzatokból).
Az ábra tartalmát (ikonok, feliratok) a modell adja a content.json "diagram_*" mezőiben,
így az ábrákon is kizárólag a célnyelv jelenik meg. (A korábbi, fixen magyar
diagram_1..diagram_7 függvények helyét egy általános, tartalomvezérelt rajzoló vette át.)

Ha saját képet szeretnél egy diára, tedd ide:
    TananyagKeszito\images\slide_1.png   (vagy slide_2.jpg, stb.)
Ilyenkor az ábra helyett a te képed kerül a diára.
"""

import json
import math
import os
import re
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import config

# ----------------------------------------------------------------------------
# BEÁLLÍTÁSOK  (ezeket nyugodtan átírhatod)
# ----------------------------------------------------------------------------
BASE = os.path.dirname(os.path.abspath(__file__))
JSON_PATH = os.path.join(BASE, "output", "content.json")
OUT_PATH = os.path.join(BASE, "output", "tananyag.pptx")
IMG_DIR = os.path.join(BASE, "images")

# Színek
NAVY = "1F2A44"
TEAL = "0F9D8A"
BLUE = "2563EB"
PURPLE = "7C3AED"
ROSE = "E11D48"
AMBER = "D97706"
GRAY = "64748B"
LIGHT = "F5F7FA"
MINT = "E6F4F1"
WHITE = "FFFFFF"

PALETTE = [TEAL, BLUE, PURPLE, AMBER, ROSE, NAVY]

FONT = "Calibri"
EMOJI_FONT = "Segoe UI Emoji"

# Az ábra helye a dián (hüvelyk)
AX, AY, AW, AH = 6.8, 1.7, 6.0, 5.1

# A dia nyelve (a main() állítja be a content.json alapján)
LANG = config.DEFAULT_LANGUAGE


def fix(text):
    return config.fix_text(text or "", LANG)


# ----------------------------------------------------------------------------
# ALAP SEGÉDFÜGGVÉNYEK
# ----------------------------------------------------------------------------
def rgb(hex_color):
    return RGBColor.from_string(hex_color)


def style_run(run, size, bold=False, color=NAVY, font=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    run.font.name = font


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def add_rect(slide, x, y, w, h, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.shadow.inherit = False
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(color)
    shp.line.fill.background()
    return shp


def add_text(slide, x, y, w, h, text, size=18, bold=False, color=NAVY,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    style_run(run, size, bold, color)
    return tb


def place_title(title_shape, text, x, y, w, h, size, color):
    title_shape.left, title_shape.top = Inches(x), Inches(y)
    title_shape.width, title_shape.height = Inches(w), Inches(h)
    tf = title_shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.text = text
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    for run in p.runs:
        style_run(run, size, True, color)


def set_bullet(paragraph, char="•"):
    """Valódi felsorolásjel behúzással (a tördelt sorok is szépen igazodnak)."""
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(0.3))))
    pPr.set("indent", str(-int(Inches(0.3))))
    bu = etree.SubElement(pPr, qn("a:buChar"))
    bu.set("char", char)


def add_panel(slide, x, y, w, h, text, fill=MINT, size=18, bold=True, color=NAVY):
    """Balra igazított szövegdoboz színes háttérrel (kulcsüzenet)."""
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.shadow.inherit = False
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    shp.line.fill.background()
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.2)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    style_run(run, size, bold, color)
    return shp


# ----------------------------------------------------------------------------
# ÁBRA-ELEMEK
# ----------------------------------------------------------------------------
def add_node(slide, cx, cy, w, h, label, icon=None, fill=TEAL, color=WHITE,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, size=16, sub=None, icon_size=None):
    """Színes alakzat középponttal megadva, ikon (emoji) + felirat + opcionális alcím."""
    shp = slide.shapes.add_shape(shape, Inches(cx - w / 2), Inches(cy - h / 2), Inches(w), Inches(h))
    shp.shadow.inherit = False
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    shp.line.fill.background()
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.04)

    first = True
    if icon:
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = icon
        style_run(run, icon_size or size + 12, False, color, EMOJI_FONT)
        first = False

    if label:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = label
        style_run(run, size, True, color)
        first = False

    if sub:
        p2 = tf.paragraphs[0] if first else tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        run2 = p2.add_run()
        run2.text = sub
        style_run(run2, max(size - 3, 10), False, color)
    return shp


def add_arrow(slide, x1, y1, x2, y2, color=GRAY, arrow=True):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = rgb(color)
    conn.line.width = Pt(2.5)
    if arrow:
        ln = conn.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
    return conn


# ----------------------------------------------------------------------------
# ÁBRA-SABLONOK   (items: (ikon, felirat, szín, alcím))
# ----------------------------------------------------------------------------
def chain_vertical(slide, items):
    """Egymás alatti lépések nyilakkal (max. 4)."""
    n = len(items)
    gap = 0.45
    node_h = min(1.3, (AH - (n - 1) * gap) / n)
    icon_size = 20 if node_h < 1.1 else None
    total = n * node_h + (n - 1) * gap
    y0 = AY + (AH - total) / 2
    cx = AX + AW / 2
    centers = [y0 + node_h / 2 + i * (node_h + gap) for i in range(n)]
    for i in range(n - 1):
        add_arrow(slide, cx, centers[i] + node_h / 2, cx, centers[i + 1] - node_h / 2)
    for (icon, label, color, sub), cy in zip(items, centers):
        add_node(slide, cx, cy, 4.4, node_h, label, icon, color, sub=sub, icon_size=icon_size)


def chain_horizontal(slide, items, node_h=2.6, gap=0.45):
    """Egymás melletti lépések nyilakkal (max. 3)."""
    n = len(items)
    node_w = (AW - (n - 1) * gap) / n
    cy = AY + AH / 2
    xs = [AX + node_w / 2 + i * (node_w + gap) for i in range(n)]
    for i in range(n - 1):
        add_arrow(slide, xs[i] + node_w / 2, cy, xs[i + 1] - node_w / 2, cy)
    for (icon, label, color, sub), cx in zip(items, xs):
        add_node(slide, cx, cy, node_w, node_h, label, icon, color, size=15, sub=sub)


def cards(slide, items, gap=0.225):
    """Egymás melletti kártyák (2-3 db)."""
    n = len(items)
    w = (AW - (n - 1) * gap) / n
    cy = AY + AH / 2
    for i, (icon, label, color, sub) in enumerate(items):
        cx = AX + w / 2 + i * (w + gap)
        add_node(slide, cx, cy, w, 3.4, label, icon, color, size=17, sub=sub, icon_size=40)


def hub(slide, items, center_label="", center_icon="💡"):
    """Középen a fő téma, körülötte az elemek (3-5 db)."""
    n = len(items)
    rx, w = {3: (2.4, 2.2), 4: (1.9, 2.2)}.get(n, (2.1, 1.8))
    ry, h = 2.0, 1.15
    cx, cy = AX + AW / 2, AY + AH / 2
    points = []
    for i in range(n):
        ang = math.radians(-90 + i * 360 / n)
        points.append((cx + rx * math.cos(ang), cy + ry * math.sin(ang)))
    for px, py in points:
        add_arrow(slide, cx, cy, px, py, arrow=False)
    add_node(slide, cx, cy, 1.6, 1.6, center_label, center_icon, NAVY, shape=MSO_SHAPE.OVAL, size=14, icon_size=26)
    for (icon, label, color, _sub), (px, py) in zip(items, points):
        add_node(slide, px, py, w, h, label, icon, color, size=15, icon_size=24)


# ----------------------------------------------------------------------------
# ÁBRA A content.json ALAPJÁN (nyelvfüggetlen)
# ----------------------------------------------------------------------------
def clip(text, limit):
    text = (text or "").strip()
    return text if len(text) <= limit else text[:limit - 1].rstrip() + "…"


def clean_icon(icon):
    icon = (icon or "").strip()
    if not icon or len(icon) > 8 or icon.isascii():
        return None
    return icon


def get_items(slide_data):
    items = []
    for i, it in enumerate(slide_data.get("diagram_items") or []):
        label = clip(fix(it.get("label")), 34)
        if label:
            items.append((clean_icon(it.get("icon")), label, PALETTE[i % len(PALETTE)],
                          clip(fix(it.get("sub")), 44) or None))
    if not items:  # régi content.json vagy üres ábra: a vázlatpontokból készül az ábra
        for i, bullet in enumerate(slide_data.get("bullet_points", [])[:4]):
            items.append((None, clip(fix(bullet), 34), PALETTE[i % len(PALETTE)], None))
    return items


def draw_diagram(slide, slide_data):
    items = get_items(slide_data)
    kind = slide_data.get("diagram_type", "chain")
    n = len(items)

    if n == 0:
        add_node(slide, AX + AW / 2, AY + AH / 2, 3.0, 3.0, "", "💡", NAVY, shape=MSO_SHAPE.OVAL, icon_size=48)
    elif n == 1:
        cards(slide, items)
    elif kind == "hub" and n >= 3:
        hub(slide, items[:5], clip(fix(slide_data.get("diagram_center")), 16))
    elif kind == "cards" and n <= 3:
        cards(slide, items)
    elif kind == "flow" and n <= 3:
        chain_horizontal(slide, items)
    else:
        chain_vertical(slide, items[:4])


def try_add_image(slide, number):
    """Ha van saját kép (images\\slide_N.png/jpg), azt teszi az ábra helyére."""
    from PIL import Image

    for ext in ("png", "jpg", "jpeg"):
        path = os.path.join(IMG_DIR, "slide_%d.%s" % (number, ext))
        if os.path.exists(path):
            with Image.open(path) as im:
                w, h = im.size
            ratio = min(AW / w, AH / h)
            iw, ih = w * ratio, h * ratio
            slide.shapes.add_picture(path, Inches(AX + (AW - iw) / 2), Inches(AY + (AH - ih) / 2),
                                     Inches(iw), Inches(ih))
            return True
    return False


# ----------------------------------------------------------------------------
# DIÁK ÉPÍTÉSE
# ----------------------------------------------------------------------------
def split_title(title):
    """'Kérdés? Alcím' / 'Cím: alcím' / 'Cím – alcím' -> (nagy cím, alcím)."""
    m = re.search(r"[?!]\s+|:\s+|\s[–—-]\s", title)
    if not m:
        return title, ""
    sep = m.group(0).strip()
    big = title[:m.start()] + (sep if sep in ("?", "!") else "")
    rest = title[m.end():]
    if not big.strip() or not rest.strip():
        return title, ""
    return big.strip(), rest.strip()


def build_title_slide(prs, layout, project_title, settings):
    slide = prs.slides.add_slide(layout)
    set_bg(slide, NAVY)

    big, rest = split_title(fix(project_title))
    size = 56 if len(big) <= 34 else 44 if len(big) <= 60 else 34

    place_title(slide.shapes.title, big, 0.9, 1.9, 11.5, 1.7, size, WHITE)
    add_rect(slide, 0.9, 3.75, 1.6, 0.08, TEAL)
    if rest:
        add_text(slide, 0.9, 4.0, 11.5, 1.3, rest, 26, color="CBD5E1")
    if settings.get("course_line"):
        add_text(slide, 0.9, 6.0, 11.5, 0.45, settings["course_line"], 16, color="94A3B8")
    if settings.get("author_line"):
        add_text(slide, 0.9, 6.45, 11.5, 0.45, settings["author_line"], 16, bold=True, color="CBD5E1")


def build_content_slide(prs, layout, data, index, total, narration):
    slide = prs.slides.add_slide(layout)
    set_bg(slide, LIGHT)
    add_rect(slide, 0, 0, 0.25, 7.5, TEAL)

    place_title(slide.shapes.title, fix(data["title"]), 0.7, 0.35, 12.0, 1.15, 26, NAVY)
    add_panel(slide, 0.7, 1.75, 5.7, 1.25, fix(data.get("key_message", "")), MINT, 18, True, NAVY)

    bullets = data.get("bullet_points", [])
    tb = slide.shapes.add_textbox(Inches(0.7), Inches(3.3), Inches(5.7), Inches(3.6))
    tf = tb.text_frame
    tf.word_wrap = True
    size = 18 if len(bullets) <= 3 else 16
    for i, text in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        run = p.add_run()
        run.text = fix(text)
        style_run(run, size, False, NAVY)
        set_bullet(p)

    number = data.get("slide_number", index)
    if not try_add_image(slide, number):
        draw_diagram(slide, data)

    add_text(slide, 11.2, 7.0, 1.6, 0.35, "%d / %d" % (index, total), 12, color=GRAY, align=PP_ALIGN.RIGHT)

    if narration:
        slide.notes_slide.notes_text_frame.text = fix(narration)


def main():
    global LANG

    if not os.path.exists(JSON_PATH):
        print("HIBA: nem találom a fájlt: " + JSON_PATH)
        sys.exit(1)

    with open(JSON_PATH, encoding="utf-8") as f:
        data = json.load(f)

    LANG = config.language_of_content(data)
    settings = config.load_settings()
    print("Nyelv: %s" % LANG)

    slides = data["presentation"]["slides"]
    narrations = {s["slide_number"]: s.get("narration", "") for s in data.get("video", {}).get("scenes", [])}

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    layout = prs.slide_layouts[5]  # "Title Only"

    build_title_slide(prs, layout, data["project"]["title"], settings)
    for i, s in enumerate(slides, start=1):
        build_content_slide(prs, layout, s, i, len(slides), narrations.get(s.get("slide_number")))

    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    prs.save(OUT_PATH)
    print("Kész! A bemutató elmentve ide: " + OUT_PATH)


if __name__ == "__main__":
    main()
