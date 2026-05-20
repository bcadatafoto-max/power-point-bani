"""
LUXURY CATALOGUE - PowerPoint Builder (9 slides)
Setiap slide = isi 1 folder dari materi/ (SLIDE 1 .. SLIDE 9).
Tema dark + gold, animasi entrance, transisi antar slide.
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

# ---------- THEME ----------
COLOR_BG_DARK = RGBColor(0x0A, 0x14, 0x22)
COLOR_BG_DARK_ALT = RGBColor(0x14, 0x1F, 0x33)
COLOR_PANEL = RGBColor(0x12, 0x1C, 0x2E)
COLOR_GOLD = RGBColor(0xD4, 0xAF, 0x37)
COLOR_GOLD_LIGHT = RGBColor(0xE8, 0xC9, 0x6A)
COLOR_GOLD_DEEP = RGBColor(0xA8, 0x84, 0x1F)
COLOR_WHITE = RGBColor(0xF6, 0xF2, 0xE8)
COLOR_SOFT = RGBColor(0xC6, 0xC2, 0xB8)
COLOR_MUTED = RGBColor(0x8A, 0x8A, 0x8A)

FONT_TITLE = "Georgia"
FONT_BODY = "Calibri"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

ROOT = Path(__file__).parent.resolve()
MATERI = ROOT / "materi"
OUT = ROOT / "PRESENTASI_LUXURY_BANI.pptx"

BRAND_NAME = "BANI CUSTOM"

SECTION_META = {
    "SLIDE 1": "CUSTOM BOX",
    "SLIDE 2": "CUSTOM BOX PRINTING & STATIONERY",
    "SLIDE 3": "SIGNATURE MERCHANDISE",
    "SLIDE 4": "PREMIUM PACKAGING & TRAVEL",
    "SLIDE 5": "MEDALI 3D",
    "SLIDE 6": "CUSTOM KIPAS",
    "SLIDE 7": "ACCESSORIES",
    "SLIDE 8": "APPAREL PRINTING",
    "SLIDE 9": "CUSTOM PACK",
}

# Layout regions
HEADER_H = Inches(1.15)
FOOTER_H = Inches(0.40)
CONTENT_TOP = HEADER_H + Inches(0.10)        # 1.25
CONTENT_BOTTOM = SLIDE_H - FOOTER_H - Inches(0.10)  # 7.0
CONTENT_LEFT = Inches(0.55)
CONTENT_RIGHT = SLIDE_W - Inches(0.55)
CONTENT_W = CONTENT_RIGHT - CONTENT_LEFT
CONTENT_H = CONTENT_BOTTOM - CONTENT_TOP


# ---------- DATA ----------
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
        low = ln.lower()
        if low.startswith("harga"):
            price = ln
        else:
            if "*" in ln:
                parts = [p.strip(" *\t") for p in ln.split("*") if p.strip(" *\t")]
                bullets.extend(parts)
            else:
                bullets.append(ln)
    return title, price, bullets


# ---------- IMAGE ----------
def img_aspect(path):
    try:
        with Image.open(path) as im:
            w, h = im.size
        return w / h if h else 1.0
    except Exception:
        return 1.0


def fit_image(slide, path, left, top, width, height, border=True, fill=False):
    """Fit-inside placement; optional gold border. If fill=True, crop-to-fill (centred)."""
    a = img_aspect(path)
    box_a = width / height
    if fill:
        # crop-to-fill: image covers the box, may overflow then we use cropping via 'srcRect' (not supported simply)
        # fallback: stretch to box; aesthetics still ok for thumbs
        pic = slide.shapes.add_picture(path, left, top, width, height)
    else:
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
        pic.line.color.rgb = COLOR_GOLD
        pic.line.width = Pt(1.0)
    return pic


# ---------- SHAPES ----------
def fill_solid(shape, rgb):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb
    shape.line.fill.background()


def add_rect(slide, left, top, width, height, rgb):
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    fill_solid(rect, rgb)
    return rect


def add_background(slide):
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, COLOR_BG_DARK)


def add_thin_line(slide, left, top, length, vertical=False, color=None, weight=Pt(1)):
    color = color or COLOR_GOLD
    if vertical:
        ln = slide.shapes.add_connector(1, left, top, left, top + length)
    else:
        ln = slide.shapes.add_connector(1, left, top, left + length, top)
    ln.line.color.rgb = color
    ln.line.width = weight
    return ln


def add_text(slide, text, left, top, width, height,
             font=FONT_TITLE, size=24, bold=False, color=COLOR_WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.15,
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


# ---------- ANIMATION & TRANSITION (XML) ----------
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def _q(prefix, tag):
    return "{%s}%s" % (NS[prefix], tag)


# Different transitions per slide for variety
TRANSITIONS = [
    ("fade", {"thruBlk": "1"}),  # slide 1 cinematic black-fade
    ("push", {"dir": "l"}),
    ("cover", {"dir": "r"}),
    ("split", {"orient": "horz", "dir": "out"}),
    ("wipe", {"dir": "r"}),
    ("zoom", {"dir": "in"}),
    ("push", {"dir": "u"}),
    ("cover", {"dir": "d"}),
    ("fade", {}),
]


def add_transition(slide, idx):
    name, attrs = TRANSITIONS[idx % len(TRANSITIONS)]
    sld = slide._element

    altC = etree.Element(_q("mc", "AlternateContent"),
                         nsmap={"mc": NS["mc"]})
    altC.set(_q("mc", "Ignorable"), "p14")

    choice = etree.SubElement(altC, _q("mc", "Choice"),
                              nsmap={"p14": NS["p14"]})
    choice.set("Requires", "p14")
    trans = etree.SubElement(choice, _q("p", "transition"))
    trans.set("spd", "med")
    trans.set(_q("p14", "dur"), "1100")
    inner = etree.SubElement(trans, _q("p", name))
    for k, v in attrs.items():
        inner.set(k, v)

    fb = etree.SubElement(altC, _q("mc", "Fallback"))
    trans2 = etree.SubElement(fb, _q("p", "transition"))
    trans2.set("spd", "med")
    inner2 = etree.SubElement(trans2, _q("p", name))
    for k, v in attrs.items():
        inner2.set(k, v)

    timing = sld.find(_q("p", "timing"))
    if timing is not None:
        sld.insert(list(sld).index(timing), altC)
    else:
        sld.append(altC)


def _entrance_effect_xml(spid, delay_ms, duration_ms=600,
                         node_type="afterEffect"):
    return f'''
    <p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:cTn id="{{CTNID}}" fill="hold" nodeType="{node_type}">
        <p:stCondLst>
          <p:cond delay="{delay_ms}"/>
        </p:stCondLst>
        <p:childTnLst>
          <p:par>
            <p:cTn id="{{CTNID2}}" fill="hold">
              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
              <p:childTnLst>
                <p:par>
                  <p:cTn id="{{CTNID3}}" presetID="10" presetClass="entr"
                         presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                    <p:childTnLst>
                      <p:set>
                        <p:cBhvr>
                          <p:cTn id="{{CTNID4}}" dur="1" fill="hold">
                            <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                          </p:cTn>
                          <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                        </p:cBhvr>
                        <p:to><p:strVal val="visible"/></p:to>
                      </p:set>
                      <p:anim calcmode="lin" valueType="num">
                        <p:cBhvr additive="base">
                          <p:cTn id="{{CTNID5}}" dur="{duration_ms}" fill="hold"/>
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
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:childTnLst>
      </p:cTn>
    </p:par>
    '''


def add_animations(slide, shape_ids, base_delay=200, step=140):
    if not shape_ids:
        return
    sld = slide._element
    for old in sld.findall(_q("p", "timing")):
        sld.remove(old)

    effects = []
    ctn_counter = [10]
    for i, spid in enumerate(shape_ids):
        delay = base_delay + i * step
        eff_xml = _entrance_effect_xml(
            spid, delay_ms=delay, duration_ms=700,
            node_type="afterEffect" if i == 0 else "withEffect")
        ids = []
        for _ in range(5):
            ctn_counter[0] += 1
            ids.append(str(ctn_counter[0]))
        eff_xml = (eff_xml.replace("{CTNID}", ids[0], 1)
                          .replace("{CTNID2}", ids[1], 1)
                          .replace("{CTNID3}", ids[2], 1)
                          .replace("{CTNID4}", ids[3], 1)
                          .replace("{CTNID5}", ids[4], 1))
        effects.append(eff_xml)

    bld_entries = "".join(
        f'<p:bldP spid="{sid}" grp="0"/>' for sid in shape_ids
    )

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
                    {''.join(effects)}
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
        {bld_entries}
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


# ---------- HEADER / FOOTER ----------
def add_section_header(slide, idx, section_title):
    # gold left band
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                  Inches(0), Inches(0),
                                  Inches(0.18), HEADER_H + Inches(0.05))
    fill_solid(band, COLOR_GOLD)

    # brand small
    add_text(slide, BRAND_NAME, Inches(0.55), Inches(0.20),
             Inches(6), Inches(0.35),
             font=FONT_BODY, size=10, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    # SECTION number large
    add_text(slide, f"SLIDE {idx:02d}",
             SLIDE_W - Inches(2.6), Inches(0.20),
             Inches(2.0), Inches(0.4),
             font=FONT_BODY, size=10, color=COLOR_GOLD_LIGHT, bold=True,
             align=PP_ALIGN.RIGHT, letter_spacing=600)

    # main section title
    add_text(slide, section_title.upper(),
             Inches(0.55), Inches(0.55),
             SLIDE_W - Inches(1.1), Inches(0.55),
             font=FONT_TITLE, size=26, bold=True, color=COLOR_WHITE,
             letter_spacing=200)

    # double rule under header
    add_thin_line(slide, Inches(0.55), HEADER_H,
                  SLIDE_W - Inches(1.1),
                  color=COLOR_GOLD, weight=Pt(1.25))
    add_thin_line(slide, Inches(0.55), HEADER_H + Emu(38000),
                  SLIDE_W - Inches(1.1),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.5))


def add_section_footer(slide, idx, total=9):
    add_thin_line(slide, Inches(0.55), SLIDE_H - Inches(0.55),
                  SLIDE_W - Inches(1.1),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.5))
    add_text(slide, f"BANI CUSTOM  ·  PREMIUM CRAFTED MERCHANDISE",
             Inches(0.55), SLIDE_H - Inches(0.40),
             Inches(8), Inches(0.3),
             font=FONT_BODY, size=9, color=COLOR_MUTED,
             letter_spacing=400)
    add_text(slide, f"{idx:02d} / {total:02d}",
             SLIDE_W - Inches(2.0), SLIDE_H - Inches(0.40),
             Inches(1.5), Inches(0.3),
             font=FONT_BODY, size=9, color=COLOR_GOLD, bold=True,
             align=PP_ALIGN.RIGHT, letter_spacing=400)


# ---------- LAYOUT BLOCKS ----------
def add_panel(slide, left, top, width, height, color=COLOR_PANEL):
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    fill_solid(rect, color)
    rect.line.color.rgb = COLOR_GOLD_DEEP
    rect.line.width = Pt(0.75)
    return rect


def add_product_text(slide, prod, left, top, width, max_h, size_title=18,
                     size_price=11, size_body=9.5, max_bullets=8,
                     compact=False):
    """Render product name + price + bullets within the area; returns total used height."""
    title, price, bullets = parse_product_text(prod["text"])
    title = (title or prod["name"]).upper()

    cur_y = top
    # title
    h = Inches(0.42 if size_title >= 18 else 0.32)
    add_text(slide, title, left, cur_y, width, h,
             font=FONT_TITLE, size=size_title, bold=True, color=COLOR_WHITE,
             letter_spacing=100)
    cur_y += h + Inches(0.02)

    # tiny gold rule
    add_thin_line(slide, left, cur_y, Inches(0.6),
                  color=COLOR_GOLD, weight=Pt(1.25))
    cur_y += Inches(0.10)

    # price
    if price:
        add_text(slide, price.upper(), left, cur_y, width, Inches(0.32),
                 font=FONT_BODY, size=size_price, bold=True,
                 color=COLOR_GOLD_LIGHT, letter_spacing=300)
        cur_y += Inches(0.34)

    # bullets
    if bullets:
        items = bullets[:max_bullets]
        lines = [("·  " + b) for b in items]
        body_h = max_h - (cur_y - top)
        if body_h < Inches(0.4):
            body_h = Inches(0.4)
        add_text(slide, lines, left, cur_y, width, body_h,
                 font=FONT_BODY, size=size_body, color=COLOR_SOFT,
                 spacing=1.30 if not compact else 1.18)
    return cur_y


# ---------- SLIDE 1 STYLE: 1 product, hero + spec + thumb strip ----------
def render_single_product(slide, prod):
    top = CONTENT_TOP
    h_total = CONTENT_H
    images = prod["images"]
    n_img = len(images)

    if n_img == 0:
        # text-only
        add_product_text(slide, prod, CONTENT_LEFT, top + Inches(0.5),
                         CONTENT_W, h_total,
                         size_title=42, size_price=18, size_body=14)
        return

    if n_img == 1:
        # 1 image: hero left, text right
        hero_w = Inches(7.0)
        fit_image(slide, images[0], CONTENT_LEFT, top,
                  hero_w, h_total - Inches(0.3))
        add_product_text(slide, prod, CONTENT_LEFT + hero_w + Inches(0.45),
                         top + Inches(0.2),
                         CONTENT_W - hero_w - Inches(0.45),
                         h_total - Inches(0.4),
                         size_title=30, size_price=15, size_body=12)
        return

    # 2..7 images: hero left + thumbs strip below + text right
    if n_img <= 7:
        hero_w = Inches(7.0)
        hero_h = h_total - Inches(1.5)
        fit_image(slide, images[0], CONTENT_LEFT, top, hero_w, hero_h)
        # thumbs (n_img-1)
        thumbs = images[1:]
        n = len(thumbs)
        gap = Inches(0.10)
        tw = (hero_w - gap * (n - 1)) / max(n, 1)
        th = Inches(1.20)
        ty = top + hero_h + Inches(0.12)
        for i, ip in enumerate(thumbs):
            fit_image(slide, ip, CONTENT_LEFT + (tw + gap) * i, ty, tw, th)
        # text right
        add_product_text(slide, prod, CONTENT_LEFT + hero_w + Inches(0.45),
                         top + Inches(0.2),
                         CONTENT_W - hero_w - Inches(0.45),
                         h_total - Inches(0.4),
                         size_title=28, size_price=14, size_body=11.5)
        return

    # Many images (>=8): hero + grid + compact text
    hero_w = Inches(5.0)
    hero_h = Inches(3.6)
    fit_image(slide, images[0], CONTENT_LEFT, top, hero_w, hero_h)
    # text under hero
    add_product_text(slide, prod, CONTENT_LEFT, top + hero_h + Inches(0.15),
                     hero_w,
                     h_total - hero_h - Inches(0.2),
                     size_title=22, size_price=12, size_body=10,
                     compact=True, max_bullets=6)
    # grid of remaining
    rest = images[1:]
    grid_x = CONTENT_LEFT + hero_w + Inches(0.30)
    grid_w = CONTENT_RIGHT - grid_x
    grid_y = top
    grid_h = h_total
    cols = 4 if len(rest) > 9 else (4 if len(rest) > 6 else 3)
    rows = (len(rest) + cols - 1) // cols
    if rows > 5:
        rows = 5
        rest = rest[:cols * rows]
    gap = Inches(0.08)
    cw = (grid_w - gap * (cols - 1)) / cols
    ch = (grid_h - gap * (rows - 1)) / rows
    for i, ip in enumerate(rest[: cols * rows]):
        r = i // cols
        c = i % cols
        x = grid_x + (cw + gap) * c
        y = grid_y + (ch + gap) * r
        fit_image(slide, ip, x, y, cw, ch)


# ---------- 2 PRODUCTS ----------
def render_two_products(slide, products):
    top = CONTENT_TOP
    h_total = CONTENT_H
    gap = Inches(0.30)
    col_w = (CONTENT_W - gap) / 2
    for i, prod in enumerate(products):
        x = CONTENT_LEFT + (col_w + gap) * i
        # decorative panel
        # main image
        images = prod["images"]
        text_h = Inches(2.0)
        img_h = h_total - text_h - Inches(0.15)

        if images:
            # hero on top, with optional thumbs
            if len(images) <= 1:
                fit_image(slide, images[0], x, top, col_w, img_h)
            else:
                # hero takes ~75% width, thumbs in column right
                hero_w = col_w * 0.66
                fit_image(slide, images[0], x, top, hero_w, img_h)
                tx = x + hero_w + Inches(0.10)
                tw = col_w - hero_w - Inches(0.10)
                rest = images[1:6]
                if rest:
                    th = (img_h - Inches(0.10) * (len(rest) - 1)) / len(rest)
                    for j, ip in enumerate(rest):
                        fit_image(slide, ip, tx, top + (th + Inches(0.10)) * j,
                                  tw, th)
        # text below
        add_product_text(slide, prod, x, top + img_h + Inches(0.15),
                         col_w, text_h,
                         size_title=22, size_price=13, size_body=11,
                         max_bullets=6)


# ---------- 3 PRODUCTS ----------
def render_three_products(slide, products):
    top = CONTENT_TOP
    h_total = CONTENT_H
    gap = Inches(0.25)
    col_w = (CONTENT_W - gap * 2) / 3
    for i, prod in enumerate(products):
        x = CONTENT_LEFT + (col_w + gap) * i
        images = prod["images"]
        text_h = Inches(2.4)
        img_h = h_total - text_h - Inches(0.15)
        if images:
            if len(images) <= 1:
                fit_image(slide, images[0], x, top, col_w, img_h)
            else:
                hero_w = col_w
                hero_h = img_h * 0.72
                fit_image(slide, images[0], x, top, hero_w, hero_h)
                # thumb row below hero
                rest = images[1:5]
                if rest:
                    th_h = img_h - hero_h - Inches(0.08)
                    th_gap = Inches(0.08)
                    th_w = (col_w - th_gap * (len(rest) - 1)) / len(rest)
                    for j, ip in enumerate(rest):
                        fit_image(slide, ip,
                                  x + (th_w + th_gap) * j,
                                  top + hero_h + Inches(0.08),
                                  th_w, th_h)
        add_product_text(slide, prod, x, top + img_h + Inches(0.15),
                         col_w, text_h,
                         size_title=18, size_price=11.5, size_body=10,
                         max_bullets=6, compact=True)


# ---------- 4 PRODUCTS (2x2) ----------
def render_four_products(slide, products):
    top = CONTENT_TOP
    h_total = CONTENT_H
    gap_x = Inches(0.30)
    gap_y = Inches(0.25)
    col_w = (CONTENT_W - gap_x) / 2
    row_h = (h_total - gap_y) / 2
    for i, prod in enumerate(products):
        r = i // 2
        c = i % 2
        x = CONTENT_LEFT + (col_w + gap_x) * c
        y = top + (row_h + gap_y) * r
        # split inside cell: image left, text right
        img_w = col_w * 0.50
        img_h = row_h - Inches(0.10)
        text_w = col_w - img_w - Inches(0.20)
        if prod["images"]:
            fit_image(slide, prod["images"][0], x, y, img_w, img_h)
            # second thumb (if any) below text or as small swatch
            if len(prod["images"]) > 1:
                # tiny strip under image
                rest = prod["images"][1:3]
                if rest:
                    th_h = Inches(0.55)
                    th_gap = Inches(0.06)
                    th_w = (img_w - th_gap * (len(rest) - 1)) / len(rest)
                    # we need space - cap image height
                    pass  # keep simple to avoid overlap
        add_product_text(slide, prod,
                         x + img_w + Inches(0.20), y + Inches(0.05),
                         text_w, row_h - Inches(0.10),
                         size_title=18, size_price=12, size_body=10.5,
                         max_bullets=6, compact=True)


# ---------- 5+ PRODUCTS (compact grid) ----------
def render_grid_products(slide, products):
    """For 5..8 products, use 4-col grid with image+name+price compact card."""
    top = CONTENT_TOP
    h_total = CONTENT_H
    n = len(products)
    cols = 4
    rows = (n + cols - 1) // cols
    gap_x = Inches(0.22)
    gap_y = Inches(0.22)
    col_w = (CONTENT_W - gap_x * (cols - 1)) / cols
    row_h = (h_total - gap_y * (rows - 1)) / rows
    for i, prod in enumerate(products):
        r = i // cols
        c = i % cols
        x = CONTENT_LEFT + (col_w + gap_x) * c
        y = top + (row_h + gap_y) * r
        img_h = row_h - Inches(1.40)
        if prod["images"]:
            fit_image(slide, prod["images"][0], x, y, col_w, img_h)
        # title + price + 2-3 bullets
        title, price, bullets = parse_product_text(prod["text"])
        title = (title or prod["name"]).upper()
        ty = y + img_h + Inches(0.08)
        add_text(slide, title, x, ty, col_w, Inches(0.32),
                 font=FONT_TITLE, size=13, bold=True, color=COLOR_WHITE,
                 letter_spacing=100)
        ty += Inches(0.34)
        if price:
            add_text(slide, price, x, ty, col_w, Inches(0.28),
                     font=FONT_BODY, size=10, bold=True,
                     color=COLOR_GOLD_LIGHT)
            ty += Inches(0.30)
        if bullets:
            small = bullets[:3]
            txt = " · ".join(small)
            add_text(slide, txt, x, ty, col_w,
                     row_h - (ty - y),
                     font=FONT_BODY, size=8.5, color=COLOR_SOFT,
                     spacing=1.20)


# ---------- BUILDER ----------
def build_slide_for_section(prs, idx, section):
    layout = prs.slide_layouts[6]
    s = prs.slides.add_slide(layout)
    add_background(s)
    add_section_header(s, idx, SECTION_META.get(section["name"], section["name"]))
    add_section_footer(s, idx)

    products = section["products"]
    n = len(products)
    if n == 0:
        return s
    if n == 1:
        render_single_product(s, products[0])
    elif n == 2:
        render_two_products(s, products)
    elif n == 3:
        render_three_products(s, products)
    elif n == 4:
        render_four_products(s, products)
    else:
        render_grid_products(s, products)

    # animations
    ids = [get_shape_id(sh) for sh in s.shapes if get_shape_id(sh)]
    add_animations(s, ids, base_delay=200, step=100)
    return s


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    sections = discover_products()
    slides = []
    for i, sec in enumerate(sections, 1):
        slides.append(build_slide_for_section(prs, i, sec))

    # transitions per slide
    for i, s in enumerate(slides):
        add_transition(s, i)

    prs.save(str(OUT))
    print(f"OK -> {OUT}  ({len(slides)} slides)")


if __name__ == "__main__":
    build()
