#!/usr/bin/env python3
"""
Fron&Co PPTX Generator
Creates presentations following the official Fron&Co visual identity (IDV).

Usage:
    python create_presentation.py input.json output.pptx

input.json format:
{
  "slides": [
    {"type": "cover",   "hero": "GROWTH PLAN", "tagline": "Welcome to your own"},
    {"type": "section", "title": "DIAGNOSTICO", "subtitle": "DE MIDIA PAGA"},
    {"type": "content", "label": "Diagnostico de", "title": "Midia Paga - Meta Ads",
     "body": "Texto do conteudo aqui..."},
    {"type": "bullets", "label": "Analise de", "title": "Titulo",
     "items": ["Item 1", "Item 2", "Item 3"]},
    {"type": "action_plan", "items": ["Acao 1", "Acao 2", "Acao 3", "Acao 4"]},
    {"type": "closing", "text": "OBRIGADO"}
  ]
}
"""

import sys
import json
import os
import subprocess
from pathlib import Path

# ── IDV Constants (EMU; 914400 EMU = 1 inch) ─────────────────────────────────
SLIDE_W = 9144000
SLIDE_H = 5143500

# Brand colors
RED_PRIMARY  = "CF1918"
RED_SECTION  = "DF2E30"
CHARCOAL     = "333030"
WHITE        = "FFFFFF"
DARK_BG      = "1C1212"
CARD_BG      = "F2F2F2"

# Fonts
FONT_DISPLAY       = "Oswald"
FONT_DISPLAY_LIGHT = "Oswald Light"
FONT_DISPLAY_SEMI  = "Oswald SemiBold"
FONT_BODY          = "Montserrat"

# Logo positions
LOGO_RIGHT_L = 7424726; LOGO_RIGHT_T = 320000
LOGO_LEFT_L  = 564201;  LOGO_LEFT_T  = 455309
LOGO_W = 1156899; LOGO_H = 374925

# Content card
CARD_L = 524225;  CARD_T = 1603875
CARD_W = 8165100; CARD_H = 3337200

# Header positions
HEADER_LABEL_L = 403125; HEADER_LABEL_T = 455311
HEADER_LABEL_W = 2414400; HEADER_LABEL_H = 431100
HEADER_TITLE_L = 403125; HEADER_TITLE_T = 773150
HEADER_TITLE_W = 8000000; HEADER_TITLE_H = 725100


def ensure_deps():
    try:
        import pptx  # noqa
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install",
                               "python-pptx", "--break-system-packages", "-q"])


def ensure_fonts():
    """Download brand fonts if possible; silently skips on failure."""
    font_dir = Path("/tmp/fron_fonts")
    font_dir.mkdir(exist_ok=True)
    fonts_needed = {
        "Oswald-Regular.ttf":
            "https://github.com/google/fonts/raw/main/ofl/oswald/static/Oswald-Regular.ttf",
        "Oswald-SemiBold.ttf":
            "https://github.com/google/fonts/raw/main/ofl/oswald/static/Oswald-SemiBold.ttf",
        "Oswald-Light.ttf":
            "https://github.com/google/fonts/raw/main/ofl/oswald/static/Oswald-Light.ttf",
        "Montserrat-Regular.ttf":
            "https://github.com/google/fonts/raw/main/ofl/montserrat/static/Montserrat-Regular.ttf",
        "Montserrat-Bold.ttf":
            "https://github.com/google/fonts/raw/main/ofl/montserrat/static/Montserrat-Bold.ttf",
        "Montserrat-SemiBold.ttf":
            "https://github.com/google/fonts/raw/main/ofl/montserrat/static/Montserrat-SemiBold.ttf",
    }
    install_targets = []
    for fname, url in fonts_needed.items():
        fpath = font_dir / fname
        if not fpath.exists():
            try:
                subprocess.run(
                    ["curl", "-sSL", "--max-time", "8", "-o", str(fpath), url],
                    stderr=subprocess.DEVNULL, timeout=10, check=False
                )
                if fpath.exists():
                    install_targets.append(str(fpath))
            except Exception:
                pass

    if install_targets:
        sys_font_dir = Path("/usr/local/share/fonts/fron")
        try:
            sys_font_dir.mkdir(parents=True, exist_ok=True)
            for f in install_targets:
                subprocess.run(["cp", f, str(sys_font_dir)],
                               check=False, timeout=5)
            subprocess.run(["fc-cache", "-f"], check=False, timeout=15,
                           stderr=subprocess.DEVNULL)
        except Exception:
            pass


ensure_deps()
ensure_fonts()

from pptx import Presentation          # noqa: E402
from pptx.util import Emu, Pt          # noqa: E402
from pptx.dml.color import RGBColor    # noqa: E402
from pptx.enum.text import PP_ALIGN    # noqa: E402
from pptx.oxml.ns import qn            # noqa: E402
import lxml.etree as etree             # noqa: E402


def rgb(hex_str):
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_bg_color(slide, hex_color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def add_textbox(slide, text, left, top, width, height,
                font_name=FONT_BODY, size_pt=16, bold=False,
                color=CHARCOAL, align=PP_ALIGN.LEFT,
                italic=False, word_wrap=True):
    txBox = slide.shapes.add_textbox(
        Emu(left), Emu(top), Emu(width), Emu(height))
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    fnt = run.font
    fnt.name = font_name
    fnt.size = Pt(size_pt)
    fnt.bold = bold
    fnt.italic = italic
    fnt.color.rgb = rgb(color)
    return txBox


def add_multiline_textbox(slide, lines, left, top, width, height,
                          font_name=FONT_BODY, size_pt=14,
                          bold=False, color=CHARCOAL,
                          align=PP_ALIGN.LEFT, line_spacing_pt=6):
    txBox = slide.shapes.add_textbox(
        Emu(left), Emu(top), Emu(width), Emu(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(line_spacing_pt)
        run = p.add_run()
        run.text = line
        fnt = run.font
        fnt.name = font_name
        fnt.size = Pt(size_pt)
        fnt.bold = bold
        fnt.color.rgb = rgb(color)
    return txBox


def add_rect(slide, left, top, width, height, fill_hex=None,
             line_hex=None, line_width_pt=0, radius=None):
    shape = slide.shapes.add_shape(
        1, Emu(left), Emu(top), Emu(width), Emu(height))
    if fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill_hex)
    else:
        shape.fill.background()
    if line_hex and line_width_pt > 0:
        shape.line.color.rgb = rgb(line_hex)
        shape.line.width = Pt(line_width_pt)
    else:
        shape.line.fill.background()
    if radius is not None:
        sp = shape._element
        prstGeom = sp.spPr.find(qn("a:prstGeom"))
        if prstGeom is not None:
            prstGeom.set("prst", "roundRect")
            avLst = prstGeom.find(qn("a:avLst"))
            if avLst is None:
                avLst = etree.SubElement(prstGeom, qn("a:avLst"))
            gd = etree.SubElement(avLst, qn("a:gd"))
            gd.set("name", "adj")
            gd.set("fmla", f"val {radius}")
    return shape


def add_logo(slide, side="right"):
    l = LOGO_RIGHT_L if side == "right" else LOGO_LEFT_L
    t = LOGO_RIGHT_T if side == "right" else LOGO_LEFT_T
    a = PP_ALIGN.RIGHT if side == "right" else PP_ALIGN.LEFT
    add_textbox(slide, "fron&co", l, t, LOGO_W, LOGO_H,
                font_name=FONT_DISPLAY_SEMI, size_pt=14,
                bold=True, color=RED_PRIMARY, align=a)


def add_content_header(slide, label, title):
    add_textbox(slide, label,
                HEADER_LABEL_L, HEADER_LABEL_T,
                HEADER_LABEL_W, HEADER_LABEL_H,
                font_name=FONT_BODY, size_pt=16,
                bold=False, color=CHARCOAL)
    add_textbox(slide, title,
                HEADER_TITLE_L, HEADER_TITLE_T,
                HEADER_TITLE_W, HEADER_TITLE_H,
                font_name=FONT_DISPLAY, size_pt=39,
                bold=True, color=RED_PRIMARY)


# ── Slide builders ────────────────────────────────────────────────────────────

def slide_cover(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg_color(slide, DARK_BG)
    add_logo(slide, "left")

    tagline = data.get("tagline", "")
    hero    = data.get("hero", "GROWTH PLAN")

    if tagline:
        add_textbox(slide, tagline,
                    2451288, 2240175, 4241400, 523200,
                    font_name=FONT_BODY, size_pt=22,
                    color=WHITE, align=PP_ALIGN.CENTER)

    add_textbox(slide, hero,
                1556550, 2724150, 6030900, 1265100,
                font_name=FONT_DISPLAY_SEMI, size_pt=78,
                color=WHITE, align=PP_ALIGN.CENTER)
    return slide


def slide_section(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg_color(slide, DARK_BG)
    add_logo(slide, "left")

    title    = data.get("title", "SECAO")
    subtitle = data.get("subtitle", "")

    # Full-width centered text block, word_wrap=False so lines stay clean
    txBox = slide.shapes.add_textbox(
        Emu(457200), Emu(1371600), Emu(8229600), Emu(2400300))
    tf = txBox.text_frame
    tf.word_wrap = False

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = title
    r1.font.name = FONT_DISPLAY_SEMI
    r1.font.size = Pt(52)
    r1.font.color.rgb = rgb(RED_SECTION)

    if subtitle:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.name = FONT_DISPLAY_SEMI
        r2.font.size = Pt(52)
        r2.font.color.rgb = rgb(WHITE)

    return slide


def slide_content(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(WHITE)

    add_logo(slide, "right")
    add_content_header(slide, data.get("label", ""), data.get("title", ""))
    add_rect(slide, CARD_L, CARD_T, CARD_W, CARD_H,
             fill_hex=CARD_BG, radius=25000)

    body = data.get("body", "")
    if body:
        inner_l = CARD_L + 182880
        inner_t = CARD_T + 182880
        inner_w = CARD_W - 365760
        inner_h = CARD_H - 365760
        lines = body.split("\n")
        add_multiline_textbox(slide, lines,
                              inner_l, inner_t, inner_w, inner_h,
                              font_name=FONT_BODY, size_pt=14,
                              color=CHARCOAL, line_spacing_pt=4)
    return slide


def slide_bullets(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(WHITE)

    add_logo(slide, "right")
    add_content_header(slide, data.get("label", ""), data.get("title", ""))
    add_rect(slide, CARD_L, CARD_T, CARD_W, CARD_H,
             fill_hex=CARD_BG, radius=25000)

    items = data.get("items", [])
    bullet_lines = [f"•  {item}" for item in items]
    add_multiline_textbox(slide, bullet_lines,
                          CARD_L + 273600, CARD_T + 182880,
                          CARD_W - 457200, CARD_H - 274000,
                          font_name=FONT_BODY, size_pt=15,
                          color=CHARCOAL, line_spacing_pt=8)
    return slide


def slide_action_plan(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(WHITE)

    add_logo(slide, "right")

    # Left: PLANO / DE / ACAO
    txBox = slide.shapes.add_textbox(
        Emu(549550), Emu(1551300), Emu(3558300), Emu(2040900))
    tf = txBox.text_frame
    tf.word_wrap = False

    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = "PLANO"
    r1.font.name = FONT_DISPLAY_LIGHT
    r1.font.size = Pt(67)
    r1.font.color.rgb = rgb(CHARCOAL)

    p2 = tf.add_paragraph()
    r2 = p2.add_run()
    r2.text = "DE"
    r2.font.name = FONT_DISPLAY_LIGHT
    r2.font.size = Pt(67)
    r2.font.color.rgb = rgb(CHARCOAL)

    p3 = tf.add_paragraph()
    r3 = p3.add_run()
    r3.text = "ACAO"
    r3.font.name = FONT_DISPLAY
    r3.font.size = Pt(67)
    r3.font.bold = True
    r3.font.color.rgb = rgb(CHARCOAL)

    # Vertical divider
    line = slide.shapes.add_connector(
        1, Emu(4619363), Emu(1592144),
        Emu(4619363), Emu(3986744))
    line.line.color.rgb = rgb(CHARCOAL)
    line.line.width = Pt(0.75)

    # Right: action items
    items = data.get("items", [])
    y_positions = [1367450, 1989900, 2612350, 3234800, 3857250]
    for i, item in enumerate(items[:5]):
        y = y_positions[i]
        add_rect(slide, 4570000, y + 55000, 114300, 114300,
                 fill_hex=RED_PRIMARY, radius=50000)
        add_textbox(slide, item,
                    4798025, y, 3700000, 608100,
                    font_name=FONT_BODY, size_pt=11,
                    bold=True, color=CHARCOAL)
    return slide


def slide_closing(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg_color(slide, DARK_BG)
    add_logo(slide, "left")

    text = data.get("text", "OBRIGADO")
    add_textbox(slide, text,
                719575, 2001450, 7704850, 1140600,
                font_name=FONT_DISPLAY_SEMI, size_pt=70,
                color=WHITE, align=PP_ALIGN.CENTER)
    return slide


SLIDE_BUILDERS = {
    "cover":       slide_cover,
    "section":     slide_section,
    "content":     slide_content,
    "bullets":     slide_bullets,
    "action_plan": slide_action_plan,
    "closing":     slide_closing,
}


def build_presentation(data, output_path):
    prs = Presentation()
    prs.slide_width  = Emu(SLIDE_W)
    prs.slide_height = Emu(SLIDE_H)

    for slide_data in data.get("slides", []):
        stype = slide_data.get("type", "content")
        builder = SLIDE_BUILDERS.get(stype)
        if builder:
            builder(prs, slide_data)
        else:
            print(f"[warn] Unknown slide type: {stype!r}", file=sys.stderr)

    prs.save(output_path)
    print(f"Saved: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python create_presentation.py input.json output.pptx")
        sys.exit(1)

    with open(sys.argv[1], encoding="utf-8") as f:
        data = json.load(f)

    build_presentation(data, sys.argv[2])
