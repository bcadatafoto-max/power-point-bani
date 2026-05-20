"""
LUXURY CATALOGUE - PowerPoint Builder
Generates a premium dark-and-gold PowerPoint catalogue from materi/ folder.
Includes per-element entrance animations and per-slide motion transitions.
"""
import os
import copy
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn, nsmap
from lxml import etree

# ---------- THEME ----------
COLOR_BG_DARK = RGBColor(0x0A, 0x14, 0x22)        # deep navy black
COLOR_BG_DARK_ALT = RGBColor(0x14, 0x1F, 0x33)    # slightly lighter
COLOR_GOLD = RGBColor(0xD4, 0xAF, 0x37)           # luxury gold
COLOR_GOLD_LIGHT = RGBColor(0xE8, 0xC9, 0x6A)
COLOR_GOLD_DEEP = RGBColor(0xA8, 0x84, 0x1F)
COLOR_WHITE = RGBColor(0xF6, 0xF2, 0xE8)
COLOR_SOFT = RGBColor(0xC6, 0xC2, 0xB8)
COLOR_MUTED = RGBColor(0x8A, 0x8A, 0x8A)

FONT_TITLE = "Georgia"        # serif for luxury feel (works on Win/Mac)
FONT_BODY = "Calibri"         # clean body
FONT_SCRIPT = "Georgia"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

ROOT = Path(__file__).parent.resolve()
MATERI = ROOT / "materi"
OUT = ROOT / "PRESENTASI_LUXURY_BANI.pptx"

BRAND_NAME = "BANI CUSTOM"
BRAND_TAGLINE = "PREMIUM CRAFTED MERCHANDISE & PACKAGING"
BRAND_SUB = "Katalog Produk Eksklusif"


# ---------- DATA ----------
def discover_products():
    """Walk materi/ and collect products in order."""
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
    """Extract a clean title, price, and bullet list from the raw txt."""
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
            # split inline asterisk-style bullets if present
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


def fit_image(slide, path, left, top, width, height, border=True):
    """Insert image fit-inside the box; centered; optional gold border."""
    a = img_aspect(path)
    box_a = width / height
    if a > box_a:
        # wider -> width-bound
        w = width
        h = int(width / a)
    else:
        h = height
        w = int(height * a)
    x = int(left + (width - w) / 2)
    y = int(top + (height - h) / 2)
    pic = slide.shapes.add_picture(path, x, y, w, h)
    if border:
        line = pic.line
        line.color.rgb = COLOR_GOLD
        line.width = Pt(1.25)
    return pic


# ---------- SHAPES ----------
def fill_solid(shape, rgb):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb
    shape.line.fill.background()


def add_rect(slide, left, top, width, height, rgb, line=False):
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    fill_solid(rect, rgb)
    if not line:
        rect.line.fill.background()
    return rect


def add_background(slide, dark=True):
    color = COLOR_BG_DARK if dark else COLOR_BG_DARK_ALT
    rect = add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, color)
    return rect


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


def add_corner_ornament(slide, mode="cover"):
    """Add subtle gold ornaments at corners."""
    # top-left frame corner
    add_thin_line(slide, Inches(0.5), Inches(0.5), Inches(1.5))
    add_thin_line(slide, Inches(0.5), Inches(0.5), Inches(1.0), vertical=True)
    # bottom-right frame corner
    add_thin_line(slide, SLIDE_W - Inches(2.0), SLIDE_H - Inches(0.5), Inches(1.5))
    add_thin_line(slide, SLIDE_W - Inches(0.5), SLIDE_H - Inches(1.5),
                  Inches(1.0), vertical=True)


def add_page_chrome(slide, brand_text=BRAND_NAME, page_label=None):
    """Header brand + bottom rule + optional page label."""
    add_text(slide, brand_text, Inches(0.55), Inches(0.30), Inches(6), Inches(0.35),
             font=FONT_BODY, size=10, color=COLOR_GOLD, bold=True, letter_spacing=400)
    if page_label:
        add_text(slide, page_label, SLIDE_W - Inches(4.05), Inches(0.30),
                 Inches(3.5), Inches(0.35),
                 font=FONT_BODY, size=10, color=COLOR_SOFT, bold=False,
                 align=PP_ALIGN.RIGHT, letter_spacing=300)
    add_thin_line(slide, Inches(0.55), Inches(0.78), SLIDE_W - Inches(1.10),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.75))
    add_thin_line(slide, Inches(0.55), SLIDE_H - Inches(0.45), SLIDE_W - Inches(1.10),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.75))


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


# Transition presets cycled through slides
TRANSITIONS = [
    # tag, attrs, motion
    ("fade", {}, None),
    ("push", {"dir": "l"}, None),
    ("cover", {"dir": "r"}, None),
    ("split", {"orient": "horz", "dir": "out"}, None),
    ("wipe", {"dir": "r"}, None),
    ("zoom", {"dir": "in"}, None),
    ("fade", {"thruBlk": "1"}, None),
    ("push", {"dir": "u"}, None),
    ("cover", {"dir": "d"}, None),
]


def add_transition(slide, idx):
    """Insert an mc:AlternateContent transition before <p:timing> per OOXML schema."""
    name, attrs, _ = TRANSITIONS[idx % len(TRANSITIONS)]
    sld = slide._element  # <p:sld>

    # Build mc:AlternateContent so PowerPoint understands p14: namespace
    altC = etree.Element(_q("mc", "AlternateContent"),
                         nsmap={"mc": NS["mc"]})
    altC.set(_q("mc", "Ignorable"), "p14")

    choice = etree.SubElement(altC, _q("mc", "Choice"),
                              nsmap={"p14": NS["p14"]})
    choice.set("Requires", "p14")
    trans = etree.SubElement(choice, _q("p", "transition"))
    trans.set("spd", "med")
    trans.set(_q("p14", "dur"), "1100")  # 1.1s, dramatic
    inner = etree.SubElement(trans, _q("p", name))
    for k, v in attrs.items():
        inner.set(k, v)

    fb = etree.SubElement(altC, _q("mc", "Fallback"))
    trans2 = etree.SubElement(fb, _q("p", "transition"))
    trans2.set("spd", "med")
    inner2 = etree.SubElement(trans2, _q("p", name))
    for k, v in attrs.items():
        inner2.set(k, v)

    # Insert BEFORE <p:timing> if it exists, else just append.
    timing = sld.find(_q("p", "timing"))
    if timing is not None:
        sld.insert(list(sld).index(timing), altC)
    else:
        sld.append(altC)


def _entrance_effect_xml(spid, preset_id, preset_class, preset_subtype,
                         delay_ms, duration_ms=600, node_type="afterEffect"):
    """Builds a <p:par> entrance effect block (fade / fly) for a given shape id."""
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
                  <p:cTn id="{{CTNID3}}" presetID="{preset_id}" presetClass="{preset_class}"
                         presetSubtype="{preset_subtype}" fill="hold" grpId="0" nodeType="withEffect">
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


def add_animations(slide, shape_ids, base_delay=200, step=180):
    """
    Adds a <p:timing> tree to slide producing a fade-in entrance for each shape
    in shape_ids, staggered by `step` ms after `base_delay` ms.
    presetID=10 (Fade), presetClass=entr, subtype=0
    """
    if not shape_ids:
        return
    sld = slide._element

    # Remove any existing timing
    for old in sld.findall(_q("p", "timing")):
        sld.remove(old)

    # Build effect blocks
    effects = []
    ctn_counter = [10]  # unique ids
    for i, spid in enumerate(shape_ids):
        delay = base_delay + i * step
        eff_xml = _entrance_effect_xml(spid, 10, "entr", "0",
                                       delay_ms=delay, duration_ms=700,
                                       node_type="afterEffect" if i == 0 else "withEffect")
        # assign unique cTn ids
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

    # bldLst (build entries) - one per shape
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
    timing_el = etree.fromstring(timing_xml)
    sld.append(timing_el)


def shape_id(shape):
    return shape._element.nvSpPr.cNvPr.get("id") if hasattr(shape._element, "nvSpPr") \
        else shape._element.find(".//" + _q("p", "nvSpPr") + "/" + _q("p", "cNvPr")).get("id") \
        if shape._element.find(".//" + _q("p", "nvSpPr")) is not None \
        else shape._element.find(".//" + _q("p", "nvPicPr") + "/" + _q("p", "cNvPr")).get("id")


def get_shape_id(shape):
    """Robustly extract numeric id from any shape (sp, pic, cxn)."""
    el = shape._element
    # search any cNvPr descendant
    for n in el.iter():
        tag = etree.QName(n).localname
        if tag == "cNvPr":
            return n.get("id")
    return None


# ---------- BACKGROUND / DECOR HELPERS ----------
def add_diagonal_glow(slide):
    """Adds a faint gold diagonal accent shape."""
    # large semi-transparent rotated rectangle bottom-right
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                  SLIDE_W - Inches(5.5), SLIDE_H - Inches(0.8),
                                  Inches(5), Inches(0.06))
    fill_solid(rect, COLOR_GOLD)
    rect.line.fill.background()


def add_double_rule(slide, left, top, width):
    add_thin_line(slide, left, top, width, color=COLOR_GOLD, weight=Pt(1.25))
    add_thin_line(slide, left, top + Emu(38000), width, color=COLOR_GOLD_DEEP, weight=Pt(0.5))


# ---------- SLIDE BUILDERS ----------
def make_blank_slide(prs):
    layout = prs.slide_layouts[6]  # blank
    return prs.slides.add_slide(layout)


def build_cover(prs):
    s = make_blank_slide(prs)
    add_background(s)
    # diagonal accent
    accent = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                Inches(0), Inches(0),
                                Inches(0.08), SLIDE_H)
    fill_solid(accent, COLOR_GOLD)

    # Top brand label
    add_text(s, "EST. PREMIUM CRAFT  ·  BANI CUSTOM",
             Inches(0.7), Inches(0.55), Inches(10), Inches(0.4),
             font=FONT_BODY, size=11, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    add_thin_line(s, Inches(0.7), Inches(1.0), Inches(2.0), color=COLOR_GOLD, weight=Pt(1.5))

    # Main title
    title = add_text(s, BRAND_NAME, Inches(0.7), Inches(1.7),
                     Inches(12), Inches(1.6),
                     font=FONT_TITLE, size=88, bold=True, color=COLOR_WHITE,
                     letter_spacing=300)

    # Tagline
    add_text(s, BRAND_TAGLINE,
             Inches(0.7), Inches(3.6), Inches(12), Inches(0.6),
             font=FONT_BODY, size=18, color=COLOR_GOLD_LIGHT, bold=True,
             letter_spacing=800)

    add_thin_line(s, Inches(0.7), Inches(4.4), Inches(3.5),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.75))

    # Sub
    add_text(s, BRAND_SUB,
             Inches(0.7), Inches(4.6), Inches(12), Inches(0.5),
             font=FONT_TITLE, size=20, italic=True, color=COLOR_SOFT)

    # Year / footer
    add_text(s, "EDITION  2026",
             Inches(0.7), SLIDE_H - Inches(1.0), Inches(8), Inches(0.4),
             font=FONT_BODY, size=11, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    add_text(s, "Crafted with precision · Delivered with elegance",
             Inches(0.7), SLIDE_H - Inches(0.65), Inches(10), Inches(0.4),
             font=FONT_BODY, size=10, italic=True, color=COLOR_MUTED)

    # decorative gold square frame on the right
    frame_x = Inches(8.5); frame_y = Inches(1.4)
    frame_w = Inches(4.2); frame_h = Inches(4.7)
    # outer gold lines
    add_thin_line(s, frame_x, frame_y, frame_w, color=COLOR_GOLD, weight=Pt(1.25))
    add_thin_line(s, frame_x, frame_y + frame_h, frame_w, color=COLOR_GOLD, weight=Pt(1.25))
    add_thin_line(s, frame_x, frame_y, frame_h, vertical=True, color=COLOR_GOLD, weight=Pt(1.25))
    add_thin_line(s, frame_x + frame_w, frame_y, frame_h, vertical=True, color=COLOR_GOLD, weight=Pt(1.25))
    # inner monogram
    add_text(s, "B", frame_x, frame_y + Inches(0.6), frame_w, Inches(3),
             font=FONT_TITLE, size=240, bold=True, color=COLOR_GOLD,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, "EXCLUSIVE CATALOG", frame_x, frame_y + Inches(3.9),
             frame_w, Inches(0.4),
             font=FONT_BODY, size=10, color=COLOR_GOLD_LIGHT, bold=True,
             align=PP_ALIGN.CENTER, letter_spacing=600)

    # animate (collect ids of shapes after accent)
    ids = []
    for shp in s.shapes:
        sid = get_shape_id(shp)
        if sid:
            ids.append(sid)
    add_animations(s, ids, base_delay=300, step=200)
    return s


def build_about(prs):
    s = make_blank_slide(prs)
    add_background(s)
    add_page_chrome(s, page_label="01  ·  TENTANG KAMI")

    add_text(s, "TENTANG KAMI",
             Inches(0.7), Inches(1.05), Inches(8), Inches(0.6),
             font=FONT_BODY, size=12, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    add_text(s, "Mengangkat standar custom\nmerchandise Indonesia.",
             Inches(0.7), Inches(1.5), Inches(11), Inches(2),
             font=FONT_TITLE, size=44, bold=True, color=COLOR_WHITE,
             spacing=1.05)

    add_thin_line(s, Inches(0.7), Inches(4.0), Inches(2.5),
                  color=COLOR_GOLD, weight=Pt(1.5))

    items = [
        ("01", "PREMIUM MATERIAL",
         "Setiap produk dibuat menggunakan bahan pilihan: leather syntetis, kayu sungkai, kanvas, stainless, dan logam zinc alloy."),
        ("02", "CUSTOM DESIGN",
         "Desain dibuat sesuai kebutuhan brand & event Anda. Cetak UV, etching, sublim, DTF, hingga 3D casting medali."),
        ("03", "TRUSTED BY BRANDS",
         "Sudah dipercaya berbagai instansi, korporat, komunitas, dan event organizer di seluruh Indonesia."),
    ]
    col_w = Inches(3.95)
    gap = Inches(0.25)
    start_x = Inches(0.7)
    y = Inches(4.4)
    for i, (num, title, body) in enumerate(items):
        x = start_x + (col_w + gap) * i
        # number
        add_text(s, num, x, y, Inches(1.0), Inches(0.6),
                 font=FONT_TITLE, size=36, bold=True, color=COLOR_GOLD,
                 letter_spacing=200)
        add_thin_line(s, x, y + Inches(0.85), Inches(1.0),
                      color=COLOR_GOLD, weight=Pt(1))
        add_text(s, title, x, y + Inches(1.0), col_w, Inches(0.5),
                 font=FONT_BODY, size=12, bold=True, color=COLOR_WHITE,
                 letter_spacing=300)
        add_text(s, body, x, y + Inches(1.5), col_w, Inches(1.6),
                 font=FONT_BODY, size=10.5, color=COLOR_SOFT, spacing=1.3)

    ids = [get_shape_id(s) for s in s.shapes if get_shape_id(s)]
    add_animations(s, ids, base_delay=200, step=120)
    return s


def build_section_divider(prs, label, title, subtitle, page_num):
    s = make_blank_slide(prs)
    add_background(s)

    # Left thick gold band
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                              Inches(0), Inches(0),
                              Inches(0.45), SLIDE_H)
    fill_solid(band, COLOR_GOLD)

    add_text(s, label,
             Inches(1.2), Inches(2.4), Inches(10), Inches(0.5),
             font=FONT_BODY, size=14, color=COLOR_GOLD, bold=True,
             letter_spacing=800)
    add_thin_line(s, Inches(1.2), Inches(3.05), Inches(1.2),
                  color=COLOR_GOLD, weight=Pt(2))
    add_text(s, title,
             Inches(1.2), Inches(3.2), Inches(11), Inches(2),
             font=FONT_TITLE, size=68, bold=True, color=COLOR_WHITE,
             spacing=1.0)
    if subtitle:
        add_text(s, subtitle,
                 Inches(1.2), Inches(5.3), Inches(11), Inches(1.5),
                 font=FONT_TITLE, size=18, italic=True, color=COLOR_SOFT,
                 spacing=1.2)
    # page corner
    add_text(s, page_num,
             SLIDE_W - Inches(2.2), SLIDE_H - Inches(0.9),
             Inches(1.7), Inches(0.5),
             font=FONT_TITLE, size=24, bold=True, color=COLOR_GOLD,
             align=PP_ALIGN.RIGHT, letter_spacing=200)
    add_text(s, "BANI CUSTOM CATALOG",
             SLIDE_W - Inches(5), SLIDE_H - Inches(0.55),
             Inches(4.5), Inches(0.35),
             font=FONT_BODY, size=9, color=COLOR_MUTED,
             align=PP_ALIGN.RIGHT, letter_spacing=400)

    ids = [get_shape_id(s) for s in s.shapes if get_shape_id(s)]
    add_animations(s, ids, base_delay=200, step=140)
    return s


def build_product_slide(prs, product, page_label):
    """One page per product: hero image left, info right, plus thumbnails strip."""
    s = make_blank_slide(prs)
    add_background(s)
    add_page_chrome(s, page_label=page_label)

    title, price, bullets = parse_product_text(product["text"])
    title = (title or product["name"]).upper()
    images = product["images"]
    if not images:
        # text-only fallback
        add_text(s, title, Inches(0.7), Inches(2), Inches(11), Inches(1),
                 font=FONT_TITLE, size=44, bold=True, color=COLOR_WHITE)
        return s

    # Hero image left
    hero_left = Inches(0.7)
    hero_top = Inches(1.2)
    hero_w = Inches(7.0)
    hero_h = Inches(5.5)
    fit_image(s, images[0], hero_left, hero_top, hero_w, hero_h, border=True)

    # text panel right
    panel_x = Inches(8.1)
    panel_w = SLIDE_W - panel_x - Inches(0.7)

    add_text(s, "PRODUK PREMIUM",
             panel_x, Inches(1.25), panel_w, Inches(0.4),
             font=FONT_BODY, size=10, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    add_thin_line(s, panel_x, Inches(1.65), Inches(1.0),
                  color=COLOR_GOLD, weight=Pt(1.5))

    # title
    add_text(s, title, panel_x, Inches(1.75), panel_w, Inches(1.5),
             font=FONT_TITLE, size=30, bold=True, color=COLOR_WHITE,
             spacing=1.05, letter_spacing=100)

    # price
    if price:
        add_text(s, price.upper(), panel_x, Inches(3.3), panel_w, Inches(0.5),
                 font=FONT_BODY, size=14, color=COLOR_GOLD_LIGHT, bold=True,
                 letter_spacing=300)
        add_thin_line(s, panel_x, Inches(3.85), panel_w - Inches(0.5),
                      color=COLOR_GOLD_DEEP, weight=Pt(0.75))

    # bullets
    if bullets:
        text_lines = []
        for b in bullets[:8]:
            text_lines.append("·  " + b)
        add_text(s, text_lines, panel_x, Inches(4.0),
                 panel_w, Inches(2.6),
                 font=FONT_BODY, size=11, color=COLOR_SOFT, spacing=1.4)

    # thumbnail strip (additional images) bottom-left under hero
    extras = images[1:5]  # up to 4
    if extras:
        thumb_y = SLIDE_H - Inches(0.4)  # placeholder; we re-anchor below hero
        # Place thumbnails as a small row on the right panel bottom
        tx = panel_x
        ty = Inches(6.1)
        tw = Inches(0.85); th = Inches(0.6)
        gap = Inches(0.10)
        for idx, ip in enumerate(extras):
            fit_image(s, ip, tx + (tw + gap) * idx, ty, tw, th, border=True)

    ids = [get_shape_id(sh) for sh in s.shapes if get_shape_id(sh)]
    add_animations(s, ids, base_delay=200, step=140)
    return s


def build_gallery_slide(prs, product, page_label, max_images=11):
    """For products with many images: hero + grid gallery + small text block."""
    s = make_blank_slide(prs)
    add_background(s)
    add_page_chrome(s, page_label=page_label)

    title, price, bullets = parse_product_text(product["text"])
    title = (title or product["name"]).upper()
    images = product["images"][:max_images]
    if not images:
        return s

    # Title block top
    add_text(s, "GALERI KOLEKSI",
             Inches(0.7), Inches(1.0), Inches(11), Inches(0.4),
             font=FONT_BODY, size=11, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    add_text(s, title,
             Inches(0.7), Inches(1.4), Inches(8), Inches(0.9),
             font=FONT_TITLE, size=36, bold=True, color=COLOR_WHITE,
             letter_spacing=100)
    if price:
        add_text(s, price,
                 Inches(8.5), Inches(1.55), Inches(4.2), Inches(0.7),
                 font=FONT_BODY, size=13, color=COLOR_GOLD_LIGHT, bold=True,
                 align=PP_ALIGN.RIGHT, letter_spacing=300)

    add_thin_line(s, Inches(0.7), Inches(2.4), SLIDE_W - Inches(1.4),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.75))

    # Hero (first) bigger on left, grid 3x3 of thumbs on right
    hero_x = Inches(0.7); hero_y = Inches(2.7)
    hero_w = Inches(5.5); hero_h = Inches(4.4)
    fit_image(s, images[0], hero_x, hero_y, hero_w, hero_h)

    # grid
    grid_x = Inches(6.5); grid_y = Inches(2.7)
    grid_w = SLIDE_W - grid_x - Inches(0.7)
    cols = 4
    rows = 3
    gap = Inches(0.10)
    cell_w = (grid_w - gap * (cols - 1)) / cols
    cell_h = (Inches(4.4) - gap * (rows - 1)) / rows
    rest = images[1:]
    for i, ip in enumerate(rest[: cols * rows]):
        r = i // cols
        c = i % cols
        x = grid_x + (cell_w + gap) * c
        y = grid_y + (cell_h + gap) * r
        fit_image(s, ip, x, y, cell_w, cell_h)

    # small description below hero
    if bullets:
        body = " · ".join(bullets[:6])
        add_text(s, body,
                 Inches(0.7), SLIDE_H - Inches(0.95),
                 SLIDE_W - Inches(1.4), Inches(0.5),
                 font=FONT_BODY, size=10, color=COLOR_SOFT, italic=True,
                 align=PP_ALIGN.CENTER)

    ids = [get_shape_id(sh) for sh in s.shapes if get_shape_id(sh)]
    add_animations(s, ids, base_delay=200, step=110)
    return s


def build_multi_product_slide(prs, products, page_label, section_title):
    """Multi-product overview slide for a section."""
    s = make_blank_slide(prs)
    add_background(s)
    add_page_chrome(s, page_label=page_label)

    add_text(s, "SECTION OVERVIEW",
             Inches(0.7), Inches(1.0), Inches(11), Inches(0.4),
             font=FONT_BODY, size=11, color=COLOR_GOLD, bold=True,
             letter_spacing=600)
    add_text(s, section_title,
             Inches(0.7), Inches(1.4), Inches(11), Inches(0.9),
             font=FONT_TITLE, size=34, bold=True, color=COLOR_WHITE)
    add_thin_line(s, Inches(0.7), Inches(2.4), SLIDE_W - Inches(1.4),
                  color=COLOR_GOLD_DEEP, weight=Pt(0.75))

    n = len(products)
    cols = min(n, 4)
    if n <= 2:
        cols = n
    elif n <= 4:
        cols = n
    else:
        cols = 4

    rows = (n + cols - 1) // cols
    avail_w = SLIDE_W - Inches(1.4)
    avail_h = Inches(4.5)
    gap = Inches(0.25)
    cell_w = (avail_w - gap * (cols - 1)) / cols
    cell_h = (avail_h - gap * (rows - 1)) / rows
    img_h = cell_h - Inches(1.1)
    start_x = Inches(0.7); start_y = Inches(2.65)

    for i, p in enumerate(products):
        r = i // cols
        c = i % cols
        x = start_x + (cell_w + gap) * c
        y = start_y + (cell_h + gap) * r
        if p["images"]:
            fit_image(s, p["images"][0], x, y, cell_w, img_h, border=True)
        title, price, _ = parse_product_text(p["text"])
        title = (title or p["name"]).upper()
        add_text(s, title, x, y + img_h + Inches(0.10), cell_w, Inches(0.4),
                 font=FONT_BODY, size=11, bold=True, color=COLOR_WHITE,
                 letter_spacing=200)
        if price:
            add_text(s, price, x, y + img_h + Inches(0.55), cell_w, Inches(0.4),
                     font=FONT_BODY, size=10, color=COLOR_GOLD_LIGHT)

    ids = [get_shape_id(sh) for sh in s.shapes if get_shape_id(sh)]
    add_animations(s, ids, base_delay=200, step=100)
    return s


def build_closing(prs):
    s = make_blank_slide(prs)
    add_background(s)
    # gold thick top band
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                              Inches(0), Inches(0),
                              SLIDE_W, Inches(0.18))
    fill_solid(band, COLOR_GOLD)

    add_text(s, "TERIMA KASIH",
             Inches(0.7), Inches(1.6), Inches(12), Inches(2),
             font=FONT_TITLE, size=96, bold=True, color=COLOR_WHITE,
             letter_spacing=300)
    add_text(s, "Mari wujudkan ide custom Anda bersama kami.",
             Inches(0.7), Inches(3.4), Inches(12), Inches(0.7),
             font=FONT_TITLE, size=22, italic=True, color=COLOR_SOFT)

    add_thin_line(s, Inches(0.7), Inches(4.4), Inches(2.5),
                  color=COLOR_GOLD, weight=Pt(2))

    # Contact items
    contacts = [
        ("CONTACT",   "+62 8XX XXXX XXXX"),
        ("INSTAGRAM", "@bani.custom"),
        ("EMAIL",     "halo@banicustom.id"),
        ("WORKSHOP",  "Indonesia"),
    ]
    cw = Inches(3.0); cy = Inches(4.8)
    for i, (k, v) in enumerate(contacts):
        x = Inches(0.7) + (cw + Inches(0.15)) * i
        add_text(s, k, x, cy, cw, Inches(0.4),
                 font=FONT_BODY, size=10, bold=True, color=COLOR_GOLD,
                 letter_spacing=600)
        add_text(s, v, x, cy + Inches(0.4), cw, Inches(0.5),
                 font=FONT_TITLE, size=18, bold=True, color=COLOR_WHITE)

    add_text(s, "BANI CUSTOM  ·  PREMIUM CRAFTED MERCHANDISE",
             Inches(0.7), SLIDE_H - Inches(0.65), Inches(12), Inches(0.4),
             font=FONT_BODY, size=10, color=COLOR_GOLD, bold=True,
             letter_spacing=600)

    ids = [get_shape_id(sh) for sh in s.shapes if get_shape_id(sh)]
    add_animations(s, ids, base_delay=200, step=160)
    return s


# ---------- COMPOSITION ----------
def label_for(section_index, page_index, total):
    return f"{section_index:02d} · HAL {page_index:02d}/{total:02d}"


# Section configuration: name, label, subtitle
SECTION_META = {
    "SLIDE 1": ("CUSTOM BOX",          "Custom luxury packaging — leather, jahit, UV cutting."),
    "SLIDE 2": ("BOX PRINTING & STATIONERY", "Premium stationery & printing untuk corporate gifting."),
    "SLIDE 3": ("SIGNATURE MERCHANDISE", "Bantal printing, enamel pin, invitation, hingga tumbler."),
    "SLIDE 4": ("PREMIUM PACKAGING & TRAVEL", "Box kayu, koper leather, dan packaging premium event."),
    "SLIDE 5": ("MEDALI 3D",           "Medali zinc alloy, brass, stainless — etching & 3D casting."),
    "SLIDE 6": ("CUSTOM KIPAS",        "Kipas custom full color untuk event, partai, & komunitas."),
    "SLIDE 7": ("ACCESSORIES",         "Goodie bag, lanyard, dan paket print photo."),
    "SLIDE 8": ("APPAREL PRINTING",    "Jersey sublim & T-Shirt DTF dengan finish premium."),
    "SLIDE 9": ("CUSTOM PACK",         "Custom packaging cetak offset — siap untuk produk Anda."),
}


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    sections = discover_products()

    slides_built = []
    slides_built.append(("cover",   build_cover(prs)))
    slides_built.append(("about",   build_about(prs)))

    section_idx = 0
    for section in sections:
        section_idx += 1
        sec_label, sec_subtitle = SECTION_META.get(
            section["name"], (section["name"], None))
        # divider
        slides_built.append((
            "divider",
            build_section_divider(prs,
                                  label=f"PART {section_idx:02d} · {section['name']}",
                                  title=sec_label,
                                  subtitle=sec_subtitle,
                                  page_num=f"PAGE {section_idx:02d}")
        ))

        products = section["products"]

        # If section has many products (>=3), add an overview multi-product slide
        if len(products) >= 3:
            slides_built.append((
                "overview",
                build_multi_product_slide(prs, products,
                                          page_label=f"PART {section_idx:02d} · OVERVIEW",
                                          section_title=sec_label)
            ))

        # For products with many images, use gallery; else product slide
        for p_idx, prod in enumerate(products):
            page_label = f"PART {section_idx:02d} · {p_idx+1:02d}/{len(products):02d}"
            if len(prod["images"]) >= 6:
                slides_built.append((
                    "gallery",
                    build_gallery_slide(prs, prod, page_label)
                ))
            else:
                slides_built.append((
                    "product",
                    build_product_slide(prs, prod, page_label)
                ))

    slides_built.append(("closing", build_closing(prs)))

    # Add transitions to every slide
    for i, (_, slide) in enumerate(slides_built):
        add_transition(slide, i)

    prs.save(str(OUT))
    print(f"OK -> {OUT}")
    print(f"Total slides: {len(slides_built)}")


if __name__ == "__main__":
    build()
