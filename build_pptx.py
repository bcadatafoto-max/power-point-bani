"""
CREATIVE EDITORIAL CATALOG — PowerPoint Builder
9 slides, satu slide per folder. Tema modern editorial:
cream + deep teal + warm coral + gold.

- Animasi: SEMUA element fade-in OTOMATIS bersamaan saat slide muncul.
- Transisi antar slide: motion (fade-through-black, push, cover, dll).
- Gambar di-CROP center-fill agar layout rapi & seragam.
"""
import os
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from lxml import etree

# ============= PALETTE — CREATIVE EDITORIAL =============
BG          = RGBColor(0xF4, 0xEF, 0xE3)  # warm cream canvas
BG_SOFT     = RGBColor(0xEC, 0xE3, 0xD0)  # tinted cream
CARD        = RGBColor(0xFF, 0xFF, 0xFF)  # white card

INK_DARK    = RGBColor(0x14, 0x2F, 0x43)  # deep teal/navy (titles)
INK_BODY    = RGBColor(0x33, 0x2E, 0x29)  # warm dark (body)
INK_MUTED   = RGBColor(0x82, 0x7A, 0x70)  # muted body

TEAL        = RGBColor(0x0F, 0x4C, 0x5C)  # primary brand
TEAL_DEEP   = RGBColor(0x07, 0x35, 0x42)
TEAL_SOFT   = RGBColor(0x9D, 0xC4, 0xC7)

CORAL       = RGBColor(0xC9, 0x5D, 0x3F)  # accent energy
CORAL_DEEP  = RGBColor(0x9C, 0x44, 0x2C)
CORAL_SOFT  = RGBColor(0xF1, 0xC8, 0xB4)

GOLD        = RGBColor(0xC8, 0x9C, 0x55)  # warm gold
GOLD_SOFT   = RGBColor(0xE5, 0xCD, 0xA0)
SAGE        = RGBColor(0x8F, 0xA9, 0x8C)

# ============= TYPOGRAPHY =============
FONT_DISPLAY = "Georgia"      # serif display (titles)
FONT_BODY    = "Calibri"      # clean sans
FONT_NUM     = "Georgia"      # numerals

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

ROOT = Path(__file__).parent.resolve()
MATERI = ROOT / "materi"
OUT = ROOT / "PRESENTASI_LUXURY_BANI.pptx"

BRAND = "BANI CUSTOM"
TAGLINE = "PREMIUM CRAFTED · SINCE 2024"

SECTION_TITLE = {
    "SLIDE 1": "CUSTOM BOX",
    "SLIDE 2": "BOX PRINTING & STATIONERY",
    "SLIDE 3": "SIGNATURE MERCHANDISE",
    "SLIDE 4": "PREMIUM PACKAGING & TRAVEL",
    "SLIDE 5": "MEDALI 3D",
    "SLIDE 6": "CUSTOM KIPAS",
    "SLIDE 7": "ACCESSORIES",
    "SLIDE 8": "APPAREL PRINTING",
    "SLIDE 9": "CUSTOM PACK",
}
SECTION_KICKER = {
    "SLIDE 1": "01  ·  COLLECTION",
    "SLIDE 2": "02  ·  COLLECTION",
    "SLIDE 3": "03  ·  COLLECTION",
    "SLIDE 4": "04  ·  COLLECTION",
    "SLIDE 5": "05  ·  COLLECTION",
    "SLIDE 6": "06  ·  COLLECTION",
    "SLIDE 7": "07  ·  COLLECTION",
    "SLIDE 8": "08  ·  COLLECTION",
    "SLIDE 9": "09  ·  COLLECTION",
}

# Layout
HEADER_H = Inches(1.20)
FOOTER_H = Inches(0.45)
PAD = Inches(0.55)
CONTENT_TOP = HEADER_H + Inches(0.05)
CONTENT_BOTTOM = SLIDE_H - FOOTER_H - Inches(0.05)
CONTENT_LEFT = PAD
CONTENT_RIGHT = SLIDE_W - PAD
CONTENT_W = CONTENT_RIGHT - CONTENT_LEFT
CONTENT_H = CONTENT_BOTTOM - CONTENT_TOP


# ============= DATA =============
def discover_products():
    sections = []
    for slide_dir in sorted(MATERI.iterdir(), key=lambda p: int(p.name.split()[-1])):
        if not slide_dir.is_dir():
            continue
        section = {"name": slide_dir.name, "products": []}
        for prod_dir in sorted(slide_dir.iterdir()):
            if not prod_dir.is_dir():
                continue
            images = sorted([p for p in prod_dir.iterdir()
                             if p.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp")])
            txts = sorted([p for p in prod_dir.iterdir() if p.suffix.lower() == ".txt"])
            text = ""
            if txts:
                text = txts[0].read_text(encoding="utf-8", errors="ignore").strip()
            section["products"].append({
                "name": prod_dir.name,
                "images": [str(p) for p in images],
                "text": text,
            })
        sections.append(section)
    return sections


def parse_product_text(raw):
    if not raw:
        return None, None, []
    lines = [l.strip() for l in raw.splitlines() if l.strip() and l.strip() != "---"]
    if not lines:
        return None, None, []
    title = lines[0]
    price = None
    bullets = []
    for ln in lines[1:]:
        if ln.lower().startswith("harga"):
            price = ln
        else:
            if "*" in ln:
                parts = [p.strip(" *\t") for p in ln.split("*") if p.strip(" *\t")]
                bullets.extend(parts)
            else:
                bullets.append(ln)
    return title, price, bullets


# ============= IMAGE =============
def img_aspect(path):
    try:
        with Image.open(path) as im:
            w, h = im.size
        return (w / h) if h else 1.0
    except Exception:
        return 1.0


def crop_fill(slide, path, left, top, width, height,
              border=True, line_color=None, line_w=Pt(0.5)):
    """Place image filling the box exactly via center-crop."""
    a = img_aspect(path)
    box_a = width / height
    pic = slide.shapes.add_picture(path, left, top, width, height)
    if a > box_a:
        crop = (1 - box_a / a) / 2
        pic.crop_left = crop
        pic.crop_right = crop
    elif a < box_a:
        crop = (1 - a / box_a) / 2
        pic.crop_top = crop
        pic.crop_bottom = crop
    if border:
        pic.line.color.rgb = line_color or GOLD
        pic.line.width = line_w
    return pic


def fit_image(slide, path, left, top, width, height, border=False, line_color=None):
    """Fit-inside (no crop), centered."""
    a = img_aspect(path)
    box_a = width / height
    if a > box_a:
        w = width
        h = int(width / a)
    else:
        h = height
        w = int(height * a)
    x = int(left + (width - w) / 2)
    y = int(top + (height - h) / 2)
    pic = slide.shapes.add_picture(path, x, y, w, h)
    if border:
        pic.line.color.rgb = line_color or GOLD
        pic.line.width = Pt(0.5)
    return pic


# ============= SHAPES =============
def fill_solid(shape, rgb):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb
    shape.line.fill.background()


def add_rect(slide, left, top, width, height, rgb, no_line=True):
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    rect.fill.solid()
    rect.fill.fore_color.rgb = rgb
    if no_line:
        rect.line.fill.background()
    return rect


def add_card(slide, left, top, width, height, fill=CARD, border=True,
             border_color=None):
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    rect.fill.solid()
    rect.fill.fore_color.rgb = fill
    if border:
        rect.line.color.rgb = border_color or GOLD_SOFT
        rect.line.width = Pt(0.5)
    else:
        rect.line.fill.background()
    return rect


def add_line(slide, left, top, length, vertical=False, color=None, weight=Pt(1)):
    color = color or TEAL
    if vertical:
        ln = slide.shapes.add_connector(1, left, top, left, top + length)
    else:
        ln = slide.shapes.add_connector(1, left, top, left + length, top)
    ln.line.color.rgb = color
    ln.line.width = weight
    return ln


def add_text(slide, text, left, top, width, height,
             font=FONT_DISPLAY, size=22, bold=False, color=INK_DARK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.20,
             italic=False, letter_spacing=None):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    if isinstance(text, str):
        text = [text]
    for i, line in enumerate(text):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        run = p.add_run()
        run.text = line
        f = run.font
        f.name = font
        f.size = Pt(size)
        f.bold = bold
        f.italic = italic
        f.color.rgb = color
        if letter_spacing is not None:
            rPr = run._r.get_or_add_rPr()
            rPr.set("spc", str(letter_spacing))
    return tb


def add_dot(slide, x, y, d=Inches(0.10), color=None):
    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, d, d)
    dot.fill.solid()
    dot.fill.fore_color.rgb = color or CORAL
    dot.line.fill.background()
    return dot


# ============= ANIMATION (auto-play, all together) =============
NS = {
    "p":   "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a":   "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "mc":  "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def _q(prefix, tag):
    return "{%s}%s" % (NS[prefix], tag)


def add_transition(slide, idx):
    """Morph transition for every slide (PowerPoint 2016+).
    Falls back to fade for older PowerPoint versions."""
    sld = slide._element

    altC = etree.Element(_q("mc", "AlternateContent"),
                         nsmap={"mc": NS["mc"]})
    altC.set(_q("mc", "Ignorable"), "p14")

    choice = etree.SubElement(altC, _q("mc", "Choice"),
                              nsmap={"p14": NS["p14"]})
    choice.set("Requires", "p14")
    trans = etree.SubElement(choice, _q("p", "transition"))
    trans.set("spd", "slow")
    trans.set(_q("p14", "dur"), "1600")
    morph = etree.SubElement(trans, _q("p14", "morph"))
    morph.set("option", "byObject")

    fb = etree.SubElement(altC, _q("mc", "Fallback"))
    trans2 = etree.SubElement(fb, _q("p", "transition"))
    trans2.set("spd", "med")
    etree.SubElement(trans2, _q("p", "fade"))

    timing = sld.find(_q("p", "timing"))
    if timing is not None:
        sld.insert(list(sld).index(timing), altC)
    else:
        sld.append(altC)


def add_animations_auto(slide, shape_ids, base_delay=0, step=40,
                        duration_ms=550):
    """
    Add fade-in entrance animations that ALL fire AUTOMATICALLY when slide
    appears (no click required). Slight stagger gives an elegant cascade,
    but every element animates almost simultaneously and finishes quickly.
    """
    if not shape_ids:
        return
    sld = slide._element
    for old in sld.findall(_q("p", "timing")):
        sld.remove(old)

    # Build effect blocks (all withEffect except the first which is afterEffect
    # so the whole group auto-plays right after slide enter)
    counter = [10]

    def next_id():
        counter[0] += 1
        return str(counter[0])

    effects_xml = []
    for i, spid in enumerate(shape_ids):
        node_type = "afterEffect" if i == 0 else "withEffect"
        delay = base_delay + i * step
        c1, c2, c3, c4 = next_id(), next_id(), next_id(), next_id()
        effects_xml.append(f'''
            <p:par>
              <p:cTn id="{c1}" presetID="10" presetClass="entr" presetSubtype="0"
                     fill="hold" grpId="0" nodeType="{node_type}">
                <p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>
                <p:childTnLst>
                  <p:set>
                    <p:cBhvr>
                      <p:cTn id="{c2}" dur="1" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      </p:cTn>
                      <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                      <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                    </p:cBhvr>
                    <p:to><p:strVal val="visible"/></p:to>
                  </p:set>
                  <p:anim calcmode="lin" valueType="num">
                    <p:cBhvr additive="base">
                      <p:cTn id="{c3}" dur="{duration_ms}" fill="hold"/>
                      <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                      <p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst>
                    </p:cBhvr>
                    <p:tavLst>
                      <p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav>
                      <p:tav tm="100000"><p:val><p:fltVal val="1"/></p:val></p:tav>
                    </p:tavLst>
                  </p:anim>
                </p:childTnLst>
              </p:cTn>
            </p:par>
        ''')

    bld = "".join(f'<p:bldP spid="{sid}" grp="0" animBg="1"/>' for sid in shape_ids)

    # The KEY: outer <p:par> has <p:cond delay="0"/> (NOT "indefinite").
    # delay="0" => animations auto-fire as soon as the slide appears.
    # All inner effects use withEffect (after the first afterEffect) so they
    # play simultaneously / lightly staggered without any user click.
    timing_xml = f'''
    <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="3" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>
                          <p:par>
                            <p:cTn id="4" fill="hold">
                              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                              <p:childTnLst>
                                {''.join(effects_xml)}
                              </p:childTnLst>
                            </p:cTn>
                          </p:par>
                        </p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
                <p:prevCondLst>
                  <p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                </p:prevCondLst>
                <p:nextCondLst>
                  <p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                </p:nextCondLst>
              </p:seq>
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
      <p:bldLst>
        {bld}
      </p:bldLst>
    </p:timing>
    '''
    sld.append(etree.fromstring(timing_xml))


def get_shape_id(shape):
    el = shape._element
    for n in el.iter():
        if etree.QName(n).localname == "cNvPr":
            return n.get("id")
    return None


# ============= HEADER / FOOTER =============
def add_background(slide):
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, BG)


def add_header(slide, idx, name):
    # Top thin teal band
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.10), TEAL)
    # left vertical accent (coral)
    add_rect(slide, 0, Inches(0.10), Inches(0.10), HEADER_H + Inches(0.05), CORAL)
    # Brand on left
    add_text(slide, BRAND, PAD, Inches(0.30),
             Inches(6), Inches(0.35),
             font=FONT_BODY, size=10, color=TEAL, bold=True,
             letter_spacing=600)
    add_text(slide, TAGLINE, PAD, Inches(0.62),
             Inches(6), Inches(0.30),
             font=FONT_BODY, size=8.5, color=INK_MUTED, italic=True,
             letter_spacing=200)

    # Section kicker right
    add_text(slide, SECTION_KICKER.get(name, name), SLIDE_W - Inches(4.0), Inches(0.30),
             Inches(3.5), Inches(0.35),
             font=FONT_BODY, size=10, color=CORAL, bold=True,
             align=PP_ALIGN.RIGHT, letter_spacing=600)
    add_text(slide, f"PAGE {idx:02d} / 09", SLIDE_W - Inches(4.0), Inches(0.62),
             Inches(3.5), Inches(0.30),
             font=FONT_BODY, size=8.5, color=INK_MUTED,
             align=PP_ALIGN.RIGHT, letter_spacing=300)

    # Section title - bold center-left
    add_text(slide, SECTION_TITLE.get(name, name).upper(),
             PAD, Inches(0.95),
             SLIDE_W - PAD * 2, Inches(0.50),
             font=FONT_DISPLAY, size=24, bold=True, color=INK_DARK,
             letter_spacing=300)

    # Decorative double-rule under header
    add_line(slide, PAD, HEADER_H, SLIDE_W - PAD * 2,
             color=TEAL, weight=Pt(1.25))
    add_line(slide, PAD, HEADER_H + Emu(38000), Inches(1.5),
             color=CORAL, weight=Pt(1.5))


def add_footer(slide, idx):
    add_line(slide, PAD, SLIDE_H - Inches(0.50), SLIDE_W - PAD * 2,
             color=TEAL, weight=Pt(0.5))
    add_text(slide, f"BANI CUSTOM  ·  CRAFTED MERCHANDISE & PACKAGING",
             PAD, SLIDE_H - Inches(0.40),
             Inches(8), Inches(0.30),
             font=FONT_BODY, size=8.5, color=INK_MUTED,
             letter_spacing=400)
    add_text(slide, f"{idx:02d} / 09",
             SLIDE_W - Inches(2.0), SLIDE_H - Inches(0.40),
             Inches(1.5), Inches(0.30),
             font=FONT_BODY, size=9, color=CORAL, bold=True,
             align=PP_ALIGN.RIGHT, letter_spacing=400)


# ============= TEXT BLOCKS =============
def render_product_textblock(slide, prod, left, top, width,
                             title_size=20, price_size=12, body_size=10.5,
                             max_bullets=8, accent_color=None,
                             max_height=None):
    """Render product title + price + bullets into a bounded area.
    `max_height` (EMU) caps how tall the bullets text frame can be so it
    never overflows its parent card."""
    accent_color = accent_color or CORAL
    title, price, bullets = parse_product_text(prod["text"])
    title = (title or prod["name"]).upper()

    cur_y = top

    # tiny accent block
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                    left, cur_y,
                                    Inches(0.30), Inches(0.06))
    accent.fill.solid()
    accent.fill.fore_color.rgb = accent_color
    accent.line.fill.background()
    cur_y += Inches(0.13)

    # title height: scale roughly with font size
    title_h = Inches(0.04 + title_size * 0.020)
    add_text(slide, title, left, cur_y, width, title_h,
             font=FONT_DISPLAY, size=title_size, bold=True, color=INK_DARK,
             letter_spacing=100, spacing=1.05)
    cur_y += title_h + Inches(0.04)

    # divider
    add_line(slide, left, cur_y, width - Inches(0.20),
             color=GOLD_SOFT, weight=Pt(0.5))
    cur_y += Inches(0.10)

    if price:
        price_h = Inches(0.04 + price_size * 0.020)
        add_text(slide, price.upper(), left, cur_y, width, price_h,
                 font=FONT_BODY, size=price_size, bold=True,
                 color=accent_color, letter_spacing=300)
        cur_y += price_h + Inches(0.10)

    if bullets:
        # cap text height so it never overflows its container
        if max_height is not None:
            bul_h = (top + max_height) - cur_y - Inches(0.05)
        else:
            bul_h = Inches(3.0)
        if bul_h < Inches(0.4):
            bul_h = Inches(0.4)

        # estimate how many bullets actually fit in the available height
        line_h_in = body_size * 1.30 / 72.0  # line height in inches
        max_fit = max(1, int(bul_h / Inches(line_h_in)))
        items = bullets[:min(max_bullets, max_fit)]
        lines = ["·  " + b for b in items]
        add_text(slide, lines, left, cur_y, width, bul_h,
                 font=FONT_BODY, size=body_size, color=INK_BODY,
                 spacing=1.30)


# ============= SLIDE 1 (1 product, 7 photos) — Hero + spec + thumb strip =============
def render_slide_1(slide, products):
    prod = products[0]
    images = prod["images"]

    top = CONTENT_TOP
    h = CONTENT_H

    # LEFT hero (cropped to ~5:4) ~ 7" x 4.85"
    hero_w = Inches(7.0)
    hero_h = Inches(4.85)
    crop_fill(slide, images[0], CONTENT_LEFT, top, hero_w, hero_h,
              border=True, line_color=GOLD)

    # thumbs (6) below hero in a tight strip
    thumbs = images[1:7]
    if thumbs:
        gap = Inches(0.12)
        n = len(thumbs)
        tw = (hero_w - gap * (n - 1)) / n
        th = h - hero_h - Inches(0.20)
        ty = top + hero_h + Inches(0.20)
        for i, ip in enumerate(thumbs):
            crop_fill(slide, ip,
                      CONTENT_LEFT + (tw + gap) * i, ty, tw, th,
                      border=True, line_color=GOLD_SOFT)

    # RIGHT — white card with product info
    card_x = CONTENT_LEFT + hero_w + Inches(0.40)
    card_w = CONTENT_RIGHT - card_x
    add_card(slide, card_x, top, card_w, h, fill=CARD,
             border=True, border_color=GOLD_SOFT)

    # Decorative small "01" in card header (does NOT overlap text)
    add_text(slide, "01",
             card_x + card_w - Inches(1.20), top + Inches(0.15),
             Inches(1.0), Inches(0.7),
             font=FONT_DISPLAY, size=42, bold=True,
             color=GOLD_SOFT, align=PP_ALIGN.RIGHT)

    pad = Inches(0.35)
    render_product_textblock(slide, prod,
                             card_x + pad, top + Inches(0.45),
                             card_w - pad * 2,
                             title_size=26, price_size=14, body_size=12,
                             max_height=h - Inches(0.45))


# ============= SLIDE 2 / 8 / 7 (2-3 products, side-by-side cards) =============
def render_n_columns(slide, products, accents=None):
    """N columns of product cards (2 or 3) with bottom-anchored text block.
    Hero image fills the available top space; optional thumb row sits between
    hero and text. Text height is bounded so nothing overflows."""
    n = len(products)
    accents = accents or [TEAL, CORAL, GOLD]
    top = CONTENT_TOP
    h = CONTENT_H
    gap = Inches(0.30)
    col_w = (CONTENT_W - gap * (n - 1)) / n

    pad = Inches(0.25)
    text_h = Inches(2.05) if n == 2 else Inches(1.85)
    thumb_h = Inches(0.85) if n == 2 else Inches(0.75)

    for i, prod in enumerate(products):
        x = CONTENT_LEFT + (col_w + gap) * i
        accent = accents[i % len(accents)]

        add_card(slide, x, top, col_w, h, fill=CARD,
                 border=True, border_color=GOLD_SOFT)
        add_rect(slide, x, top, Inches(0.30), Inches(0.06), accent)

        images = prod["images"]
        has_thumbs = bool(images and len(images) > 1)

        # Compute regions bottom-up
        text_top = top + h - pad - text_h
        if has_thumbs:
            thumb_top = text_top - thumb_h - Inches(0.18)
            hero_bottom = thumb_top - Inches(0.10)
        else:
            hero_bottom = text_top - Inches(0.20)
        hero_top = top + pad
        hero_h = hero_bottom - hero_top
        hero_w = col_w - pad * 2

        # Hero
        if images and hero_h > Inches(1.0):
            crop_fill(slide, images[0], x + pad, hero_top,
                      hero_w, hero_h,
                      border=True, line_color=GOLD_SOFT)

        # Thumbs
        if has_thumbs:
            extras = images[1:5]
            tg = Inches(0.08)
            tn = len(extras)
            tw = (hero_w - tg * (tn - 1)) / tn
            for j, ip in enumerate(extras):
                crop_fill(slide, ip,
                          x + pad + (tw + tg) * j, thumb_top,
                          tw, thumb_h,
                          border=True, line_color=GOLD_SOFT)

        # Text block (bounded)
        render_product_textblock(slide, prod,
                                 x + pad, text_top, hero_w,
                                 title_size=20 if n == 2 else 17,
                                 price_size=12.5 if n == 2 else 11,
                                 body_size=11 if n == 2 else 10,
                                 max_bullets=6 if n == 2 else 5,
                                 accent_color=accent,
                                 max_height=text_h)


# ============= SLIDE 3 (4 products, 2x2) =============
def render_2x2(slide, products):
    accents = [TEAL, CORAL, GOLD, SAGE]
    top = CONTENT_TOP
    h = CONTENT_H
    gx = Inches(0.25)
    gy = Inches(0.20)
    col_w = (CONTENT_W - gx) / 2
    row_h = (h - gy) / 2
    for i, prod in enumerate(products):
        r = i // 2
        c = i % 2
        x = CONTENT_LEFT + (col_w + gx) * c
        y = top + (row_h + gy) * r
        accent = accents[i % len(accents)]

        add_card(slide, x, y, col_w, row_h, fill=CARD,
                 border=True, border_color=GOLD_SOFT)
        add_rect(slide, x, y, Inches(0.30), Inches(0.06), accent)

        # left half: image (cropped square-ish)
        pad = Inches(0.20)
        img_w = col_w * 0.42
        img_h = row_h - pad * 2 - Inches(0.10)
        if prod["images"]:
            crop_fill(slide, prod["images"][0],
                      x + pad, y + pad + Inches(0.05),
                      img_w, img_h,
                      border=True, line_color=GOLD_SOFT)

        # right half: text — bounded by cell height
        tx = x + pad + img_w + Inches(0.20)
        tw = col_w - (img_w + pad + Inches(0.20) + pad)
        ty = y + pad + Inches(0.05)
        text_max = row_h - pad * 2 - Inches(0.10)
        render_product_textblock(slide, prod,
                                 tx, ty, tw,
                                 title_size=17, price_size=11.5, body_size=10.5,
                                 max_bullets=6, accent_color=accent,
                                 max_height=text_max)


# ============= SLIDE 4 (7 products, 4-col compact card grid) =============
def render_compact_grid(slide, products):
    """4-col x 2-row compact card grid (last row may have fewer cells).
    Each card shows: image, title, price, and ONE short detail line.
    Bullets are intentionally omitted to avoid overflow in tight cells."""
    accents = [TEAL, CORAL, GOLD, SAGE, TEAL_DEEP, CORAL_DEEP, TEAL]
    top = CONTENT_TOP
    h = CONTENT_H
    n = len(products)
    cols = 4
    rows = (n + cols - 1) // cols
    gx = Inches(0.18)
    gy = Inches(0.20)
    col_w = (CONTENT_W - gx * (cols - 1)) / cols
    row_h = (h - gy * (rows - 1)) / rows

    for i, prod in enumerate(products):
        r = i // cols
        c = i % cols
        x = CONTENT_LEFT + (col_w + gx) * c
        y = top + (row_h + gy) * r
        accent = accents[i % len(accents)]

        add_card(slide, x, y, col_w, row_h, fill=CARD,
                 border=True, border_color=GOLD_SOFT)
        # accent strip top
        add_rect(slide, x, y, col_w, Inches(0.06), accent)

        # Reserve generous bottom area for title + price (+ small note)
        text_h = Inches(1.40)
        pad = Inches(0.18)
        img_top = y + Inches(0.18)
        img_h = row_h - text_h - Inches(0.18) - Inches(0.10)
        img_w = col_w - pad * 2

        if prod["images"]:
            crop_fill(slide, prod["images"][0],
                      x + pad, img_top, img_w, img_h,
                      border=True, line_color=GOLD_SOFT)

        # Text block
        title, price, bullets = parse_product_text(prod["text"])
        title = (title or prod["name"]).upper()
        ty = img_top + img_h + Inches(0.12)

        add_text(slide, title, x + pad, ty, img_w, Inches(0.40),
                 font=FONT_DISPLAY, size=12.5, bold=True,
                 color=INK_DARK, letter_spacing=100, spacing=1.05)
        ty += Inches(0.38)

        if price:
            add_text(slide, price.upper(), x + pad, ty, img_w, Inches(0.30),
                     font=FONT_BODY, size=10, bold=True, color=accent,
                     letter_spacing=200)
            ty += Inches(0.30)

        # short detail: take first 1 bullet, trim if long
        if bullets:
            line = bullets[0]
            if len(line) > 38:
                line = line[:36] + ".."
            add_text(slide, line, x + pad, ty, img_w,
                     y + row_h - ty - Inches(0.10),
                     font=FONT_BODY, size=8.5, color=INK_BODY,
                     italic=True, spacing=1.18)


# ============= SLIDE 5 — MEDALI 3D — Hero card + 11 photo grid =============
def render_slide_5(slide, products):
    prod = products[0]
    images = prod["images"][:11]
    title, _, _ = parse_product_text(prod["text"])
    title = (title or prod["name"]).upper()

    top = CONTENT_TOP
    h = CONTENT_H

    # LEFT card: spec + price tiers
    card_w = Inches(4.6)
    add_card(slide, CONTENT_LEFT, top, card_w, h, fill=CARD,
             border=True, border_color=GOLD_SOFT)
    # accent bar
    add_rect(slide, CONTENT_LEFT, top, Inches(0.40), Inches(0.07), CORAL)

    pad = Inches(0.30)
    cy = top + Inches(0.30)
    add_text(slide, title, CONTENT_LEFT + pad, cy,
             card_w - pad * 2, Inches(0.50),
             font=FONT_DISPLAY, size=22, bold=True, color=INK_DARK,
             letter_spacing=200)
    cy += Inches(0.50)

    add_text(slide, "ZINC ALLOY · BRASS · STAINLESS",
             CONTENT_LEFT + pad, cy, card_w - pad * 2, Inches(0.25),
             font=FONT_BODY, size=9, bold=True, color=CORAL,
             letter_spacing=400)
    cy += Inches(0.28)

    add_line(slide, CONTENT_LEFT + pad, cy, card_w - pad * 2,
             color=GOLD_SOFT, weight=Pt(0.5))
    cy += Inches(0.10)

    add_text(slide, "STARTING FROM",
             CONTENT_LEFT + pad, cy, card_w - pad * 2, Inches(0.22),
             font=FONT_BODY, size=8.5, bold=True, color=INK_MUTED,
             letter_spacing=400)
    cy += Inches(0.22)
    add_text(slide, "Rp 55.000 / pcs",
             CONTENT_LEFT + pad, cy, card_w - pad * 2, Inches(0.40),
             font=FONT_DISPLAY, size=20, bold=True, color=TEAL,
             letter_spacing=100)
    cy += Inches(0.42)

    add_text(slide, "VOLUME PRICING",
             CONTENT_LEFT + pad, cy, card_w - pad * 2, Inches(0.22),
             font=FONT_BODY, size=8.5, bold=True, color=INK_MUTED,
             letter_spacing=400)
    cy += Inches(0.22)

    # Price tier table — compact rows
    tiers = [
        ("100  pcs",  "Rp 130.000"),
        ("200  pcs",  "Rp 120.000"),
        ("300  pcs",  "Rp 105.000"),
        ("400  pcs",  "Rp  85.000"),
        ("500  pcs",  "Rp  60.000"),
        ("1000 pcs",  "Rp  55.000"),
    ]
    row_h = Inches(0.23)
    for q, p in tiers:
        add_text(slide, q, CONTENT_LEFT + pad, cy,
                 (card_w - pad * 2) * 0.5, row_h,
                 font=FONT_BODY, size=10, color=INK_BODY)
        add_text(slide, p, CONTENT_LEFT + pad + (card_w - pad * 2) * 0.5, cy,
                 (card_w - pad * 2) * 0.5, row_h,
                 font=FONT_BODY, size=10, bold=True, color=CORAL,
                 align=PP_ALIGN.RIGHT)
        cy += row_h

    cy += Inches(0.10)
    add_line(slide, CONTENT_LEFT + pad, cy, card_w - pad * 2,
             color=GOLD_SOFT, weight=Pt(0.5))
    cy += Inches(0.08)

    # Description — bound height to remaining card area
    remaining = (top + h) - cy - Inches(0.20)
    if remaining > Inches(0.35):
        add_text(slide,
                 "Etching 2D & 3D casting · Plating gold, silver, copper, antique. Pengiriman seluruh Indonesia.",
                 CONTENT_LEFT + pad, cy, card_w - pad * 2, remaining,
                 font=FONT_BODY, size=9, color=INK_BODY, italic=True,
                 spacing=1.25)

    # RIGHT — photo grid (4 cols x 3 rows = 12 cells, 11 used)
    grid_x = CONTENT_LEFT + card_w + Inches(0.30)
    grid_w = CONTENT_RIGHT - grid_x
    cols = 4; rows = 3
    gp = Inches(0.10)
    cw = (grid_w - gp * (cols - 1)) / cols
    ch = (h - gp * (rows - 1)) / rows
    for i, ip in enumerate(images[: cols * rows]):
        r = i // cols
        c = i % cols
        crop_fill(slide, ip,
                  grid_x + (cw + gp) * c, top + (ch + gp) * r,
                  cw, ch, border=True, line_color=GOLD_SOFT)


# ============= SLIDE 6 — CUSTOM KIPAS — 3 variant strips + 18 photo grid =============
def render_slide_6(slide, products):
    prod = products[0]
    images = prod["images"][:18]

    top = CONTENT_TOP
    h = CONTENT_H

    # TOP strip: 3 variant cards horizontally
    strip_h = Inches(1.55)
    strip_y = top
    n_variants = 3
    gap_v = Inches(0.20)
    var_w = (CONTENT_W - gap_v * (n_variants - 1)) / n_variants
    variants = [
        ("PVC PREMIUM",
         "Rp 8.500 / pcs",
         "MOQ 1000 pcs · diameter 15cm",
         "Cetak 2 sisi · bebas pilih warna gagang",
         CORAL),
        ("STICKER PP 0,5mm",
         "Rp 11.000 / pcs",
         "MOQ 100 pcs · diameter 15cm",
         "Full color 2 sisi · finishing punch die-cut",
         TEAL),
        ("CARTON",
         "Rp 7.500 / pcs",
         "MOQ 100 pcs · diameter 15 & 17cm",
         "Cetak print 2 sisi · banyak pilihan warna",
         GOLD),
    ]
    for i, (name, price, line1, line2, accent) in enumerate(variants):
        x = CONTENT_LEFT + (var_w + gap_v) * i
        add_card(slide, x, strip_y, var_w, strip_h,
                 fill=CARD, border=True, border_color=GOLD_SOFT)
        add_rect(slide, x, strip_y, Inches(0.30), Inches(0.06), accent)
        pad = Inches(0.25)
        add_text(slide, name, x + pad, strip_y + Inches(0.18),
                 var_w - pad * 2, Inches(0.4),
                 font=FONT_DISPLAY, size=15, bold=True, color=INK_DARK,
                 letter_spacing=200)
        add_text(slide, price, x + pad, strip_y + Inches(0.55),
                 var_w - pad * 2, Inches(0.35),
                 font=FONT_BODY, size=12.5, bold=True, color=accent,
                 letter_spacing=200)
        add_text(slide, line1, x + pad, strip_y + Inches(0.95),
                 var_w - pad * 2, Inches(0.30),
                 font=FONT_BODY, size=9.5, color=INK_BODY)
        add_text(slide, line2, x + pad, strip_y + Inches(1.20),
                 var_w - pad * 2, Inches(0.30),
                 font=FONT_BODY, size=9.5, color=INK_BODY)

    # BOTTOM grid: 6 cols x 3 rows = 18 cropped square thumbnails
    grid_y = strip_y + strip_h + Inches(0.20)
    grid_h = h - strip_h - Inches(0.20)
    cols = 6
    rows = 3
    gp = Inches(0.08)
    cw = (CONTENT_W - gp * (cols - 1)) / cols
    ch = (grid_h - gp * (rows - 1)) / rows
    for i, ip in enumerate(images):
        r = i // cols
        c = i % cols
        crop_fill(slide, ip,
                  CONTENT_LEFT + (cw + gp) * c,
                  grid_y + (ch + gp) * r,
                  cw, ch, border=True, line_color=GOLD_SOFT)


# ============= SLIDE 9 — CUSTOM PACK — Hero + spec + 7 thumbs =============
def render_slide_9(slide, products):
    prod = products[0]
    images = prod["images"]
    top = CONTENT_TOP
    h = CONTENT_H

    # LEFT hero
    hero_w = Inches(6.5)
    hero_h = Inches(4.7)
    crop_fill(slide, images[0], CONTENT_LEFT, top, hero_w, hero_h,
              border=True, line_color=GOLD)

    # Thumbs row below hero
    thumbs = images[1:8]
    if thumbs:
        gap = Inches(0.10)
        n = len(thumbs)
        tw = (hero_w - gap * (n - 1)) / n
        th = h - hero_h - Inches(0.20)
        ty = top + hero_h + Inches(0.20)
        for i, ip in enumerate(thumbs):
            crop_fill(slide, ip,
                      CONTENT_LEFT + (tw + gap) * i, ty, tw, th,
                      border=True, line_color=GOLD_SOFT)

    # RIGHT card
    card_x = CONTENT_LEFT + hero_w + Inches(0.40)
    card_w = CONTENT_RIGHT - card_x
    add_card(slide, card_x, top, card_w, h, fill=CARD,
             border=True, border_color=GOLD_SOFT)
    add_rect(slide, card_x, top, Inches(0.40), Inches(0.07), CORAL)

    # Decorative small "09" tucked in corner
    add_text(slide, "09",
             card_x + card_w - Inches(1.20), top + Inches(0.15),
             Inches(1.0), Inches(0.7),
             font=FONT_DISPLAY, size=42, bold=True,
             color=GOLD_SOFT, align=PP_ALIGN.RIGHT)

    pad = Inches(0.35)
    render_product_textblock(slide, prod,
                             card_x + pad, top + Inches(0.50),
                             card_w - pad * 2,
                             title_size=26, price_size=14, body_size=12,
                             max_height=h - Inches(0.50))


# ============= MASTER BUILDER =============
def build_section_slide(prs, idx, section):
    layout = prs.slide_layouts[6]  # blank
    s = prs.slides.add_slide(layout)
    add_background(s)
    add_header(s, idx, section["name"])
    add_footer(s, idx)

    products = section["products"]
    if not products:
        return s

    name = section["name"]
    if name == "SLIDE 1":
        render_slide_1(s, products)
    elif name == "SLIDE 5":
        render_slide_5(s, products)
    elif name == "SLIDE 6":
        render_slide_6(s, products)
    elif name == "SLIDE 9":
        render_slide_9(s, products)
    else:
        n = len(products)
        if n == 2:
            render_n_columns(s, products, accents=[TEAL, CORAL])
        elif n == 3:
            render_n_columns(s, products, accents=[TEAL, CORAL, GOLD])
        elif n == 4:
            render_2x2(s, products)
        elif n >= 5:
            render_compact_grid(s, products)
        else:
            render_n_columns(s, products)

    # Animations: ALL elements fade-in automatically together with slight stagger
    ids = [get_shape_id(sh) for sh in s.shapes if get_shape_id(sh)]
    add_animations_auto(s, ids, base_delay=0, step=35, duration_ms=550)
    return s


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    sections = discover_products()
    slides = []
    for i, sec in enumerate(sections, 1):
        slides.append(build_section_slide(prs, i, sec))

    for i, s in enumerate(slides):
        add_transition(s, i)

    prs.save(str(OUT))
    print(f"OK -> {OUT}  ({len(slides)} slides)")


if __name__ == "__main__":
    build()
