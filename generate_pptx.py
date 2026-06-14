#!/usr/bin/env python3
"""
docx → PowerPoint con 4 LAYOUTS estructuralmente diferentes.

LAYOUTS (estructura, posiciones y tipografía DISTINTAS):
  dark_bar    — Fondo oscuro | barra de título full-width arriba | texto grande
  light_card  — Fondo claro  | badge pill "HORA" arriba-izq | contenido en tarjeta
  sidebar     — Fondo claro  | sidebar lateral coloreado con HORA+título
  minimal     — Fondo claro  | barra vertical izquierda | tipografía editorial

TEMAS (2 variantes de color por layout = 8 temas):
  navy_gold      dark_bar    Azul marino + Oro
  forest_dark    dark_bar    Verde selva + Verde menta
  light_blue     light_card  Blanco + Azul marino
  light_burgundy light_card  Crema + Borgoña
  sidebar_teal   sidebar     Sidebar Teal
  sidebar_indigo sidebar     Sidebar Índigo
  minimal_slate  minimal     Minimal Pizarra
  minimal_amber  minimal     Minimal Ámbar

Uso:
  python generate_pptx.py entrada.docx salida.pptx --theme light_blue
  python generate_pptx.py entrada.docx salida.pptx --all-themes
"""

import re
import argparse
from dataclasses import dataclass
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN


# ══════════════════════════════════════════════════════════════════
#  CONSTANTES GLOBALES
# ══════════════════════════════════════════════════════════════════
SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)

# Fuentes por layout
FONT_SERIF    = "Georgia"        # títulos dark_bar / minimal
FONT_SANS     = "Calibri"        # cuerpo universal
FONT_TITLE_LC = "Trebuchet MS"   # títulos light_card / sidebar


def rgb(r, g, b) -> RGBColor:
    return RGBColor(r, g, b)


# ══════════════════════════════════════════════════════════════════
#  TEMAS
# ══════════════════════════════════════════════════════════════════

@dataclass
class Theme:
    name: str
    layout: str         # 'dark_bar' | 'light_card' | 'sidebar' | 'minimal'
    bg: RGBColor        # fondo principal
    panel: RGBColor     # barra de título / sidebar / tarjeta
    accent: RGBColor    # líneas decorativas, badge, iconos
    title_text: RGBColor
    body_text: RGBColor
    citation: RGBColor  # citas bíblicas resaltadas
    muted: RGBColor     # texto secundario, subtítulos


THEMES: dict[str, Theme] = {

    # ── dark_bar: Fondo oscuro, barra de título full-width ────────
    "navy_gold": Theme(
        name="Azul Marino + Oro", layout="dark_bar",
        bg=rgb(0x08, 0x14, 0x30), panel=rgb(0x0E, 0x1F, 0x45),
        accent=rgb(0xC9, 0xA8, 0x4C),
        title_text=WHITE, body_text=rgb(0xD8, 0xD0, 0xBE),
        citation=rgb(0xF5, 0xC2, 0x42), muted=rgb(0xC9, 0xA8, 0x4C),
    ),
    "forest_dark": Theme(
        name="Verde Selva", layout="dark_bar",
        bg=rgb(0x06, 0x1A, 0x10), panel=rgb(0x0A, 0x2A, 0x1A),
        accent=rgb(0x5C, 0xC8, 0x8A),
        title_text=WHITE, body_text=rgb(0xC0, 0xD8, 0xC0),
        citation=rgb(0x7F, 0xE8, 0xA8), muted=rgb(0x5C, 0xC8, 0x8A),
    ),

    # ── light_card: Fondo claro, badge pill, tarjeta de contenido ─
    "light_blue": Theme(
        name="Claro — Azul Marino", layout="light_card",
        bg=rgb(0xFA, 0xFA, 0xF7), panel=rgb(0xEB, 0xF0, 0xF8),
        accent=rgb(0x1A, 0x3C, 0x6E),
        title_text=rgb(0x0D, 0x1B, 0x3E), body_text=rgb(0x1A, 0x20, 0x38),
        citation=rgb(0x08, 0x3A, 0xA8), muted=rgb(0x5A, 0x72, 0x9A),
    ),
    "light_burgundy": Theme(
        name="Claro — Borgoña", layout="light_card",
        bg=rgb(0xFD, 0xFA, 0xF8), panel=rgb(0xF7, 0xED, 0xED),
        accent=rgb(0x7B, 0x1F, 0x35),
        title_text=rgb(0x2A, 0x07, 0x14), body_text=rgb(0x28, 0x14, 0x14),
        citation=rgb(0x8A, 0x18, 0x2E), muted=rgb(0x8A, 0x4A, 0x56),
    ),

    # ── sidebar: Sidebar lateral coloreado con HORA + título ──────
    "sidebar_teal": Theme(
        name="Sidebar Teal", layout="sidebar",
        bg=WHITE, panel=rgb(0x0D, 0x6E, 0x6A),
        accent=rgb(0x09, 0x50, 0x4D),
        title_text=WHITE, body_text=rgb(0x10, 0x1E, 0x28),
        citation=rgb(0x09, 0x55, 0x52), muted=rgb(0xA0, 0xD8, 0xD5),
    ),
    "sidebar_indigo": Theme(
        name="Sidebar Índigo", layout="sidebar",
        bg=WHITE, panel=rgb(0x2D, 0x1B, 0x6B),
        accent=rgb(0x1E, 0x10, 0x50),
        title_text=WHITE, body_text=rgb(0x14, 0x10, 0x30),
        citation=rgb(0x2D, 0x1B, 0x6B), muted=rgb(0xB0, 0xA0, 0xE0),
    ),

    # ── minimal: Barra vertical izquierda, tipografía editorial ───
    "minimal_slate": Theme(
        name="Minimal Pizarra", layout="minimal",
        bg=rgb(0xF8, 0xF9, 0xFB), panel=rgb(0xE5, 0xE8, 0xF2),
        accent=rgb(0x2E, 0x5C, 0xE8),
        title_text=rgb(0x10, 0x18, 0x30), body_text=rgb(0x22, 0x2A, 0x40),
        citation=rgb(0x1A, 0x4A, 0xD4), muted=rgb(0x70, 0x80, 0xA8),
    ),
    "minimal_amber": Theme(
        name="Minimal Ámbar", layout="minimal",
        bg=rgb(0xFE, 0xFC, 0xF5), panel=rgb(0xF8, 0xF0, 0xD8),
        accent=rgb(0xB8, 0x72, 0x08),
        title_text=rgb(0x18, 0x10, 0x00), body_text=rgb(0x28, 0x1E, 0x08),
        citation=rgb(0x96, 0x58, 0x00), muted=rgb(0x88, 0x70, 0x38),
    ),
}

# Tamaños de fuente y límite de caracteres por layout
LAYOUT_CONFIG = {
    "dark_bar":   {"title_pt": Pt(30), "body_pt": Pt(26), "max_chars": 500},
    "light_card": {"title_pt": Pt(28), "body_pt": Pt(13), "max_chars": 750},
    "sidebar":    {"title_pt": Pt(22), "body_pt": Pt(12.5), "max_chars": 900},
    "minimal":    {"title_pt": Pt(32), "body_pt": Pt(13.5), "max_chars": 700},
}



# ══════════════════════════════════════════════════════════════════
#  REGEX — CITAS BÍBLICAS
#  Solo resalta "Libro + número", nunca nombres solos ni palabras.
# ══════════════════════════════════════════════════════════════════
_LIBROS = (
    r'(?:'
    r'G[eé]n(?:[eé]sis)?\.?|[EÉ]x(?:odo)?\.?|Lev(?:[ií]tico)?\.?|'
    r'N[uú]m(?:eros)?\.?|Deu(?:teronomio)?\.?|Dt\.?|'
    r'Jos(?:u[eé])?\.?|Jue(?:ces)?\.?|Jues?\.?|Rut\.?|'
    r'(?:[12]\s*)?Sam(?:uel)?\.?|'
    r'(?:[12]\s*)?Re(?:y(?:es?)?)?\.?|'
    r'(?:[12]\s*)?Cr(?:ón(?:ica[s]?)?)?\.?|Crón?(?:icas)?\.?|'
    r'Esd(?:ras)?\.?|Neh(?:em[ií]as)?\.?|Est(?:er)?\.?|'
    r'Job\.?|Sal(?:mos)?\.?|Prov?(?:erbios)?\.?|'
    r'Ecl?(?:esiastés)?\.?|Cant(?:ares)?\.?|'
    r'Is(?:a[ií]as)?\.?|Jer(?:em[ií]as)?\.?|Lam(?:entaciones)?\.?|'
    r'Ez(?:equiel)?\.?|Dan(?:iel)?\.?|'
    r'Os(?:eas)?\.?|Joel\.?|Am(?:[oó]s)?\.?|Abd(?:[ií]as)?\.?|'
    r'Jon(?:[aá]s)?\.?|Miq(?:ueas)?\.?|Nah(?:[uú]m)?\.?|'
    r'Hab(?:acuc)?\.?|Sof(?:on[ií]as)?\.?|Hag(?:eo)?\.?|'
    r'Zac(?:ar[ií]as)?\.?|Mal(?:aqu[ií]as)?\.?|'
    r'Mat(?:eo)?\.?|Mar(?:cos)?\.?|Luc(?:as)?\.?|Juan\.?|Hech(?:os)?\.?|'
    r'Rom(?:anos)?\.?|(?:[12]\s*)?Cor(?:intios)?\.?|G[aá]l(?:atas)?\.?|'
    r'Ef(?:esios)?\.?|Fil(?:ipenses)?\.?|Col(?:osenses)?\.?|'
    r'(?:[12]\s*)?Tes(?:alonicenses)?\.?|(?:[12]\s*)?Tim(?:oteo)?\.?|'
    r'Tito\.?|Heb(?:reos)?\.?|Stg\.?|Sant(?:iago)?\.?|'
    r'(?:[12]\s*)?Ped(?:ro)?\.?|(?:[123]\s*)?Juan\.?|'
    r'Jud(?:as)?\.?|Ap(?:ocalipsis)?\.?'
    r')'
)
BIBLE_REF = re.compile(
    r'\b(?:[1-3]\s*)?'
    + _LIBROS
    + r'\.?[\s.]?(?=\d)'
    r'\d+(?:[:\.\-]\d+)*'
    r'(?:[,;\s]+\d+(?:[:\.\-]\d+)*)*'
    r'(?:\-\d+)?',
    re.IGNORECASE,
)


# ══════════════════════════════════════════════════════════════════
#  HELPERS COMUNES
# ══════════════════════════════════════════════════════════════════

def set_bg(slide, color: RGBColor):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, color: RGBColor, border=None):
    sh = slide.shapes.add_shape(1, left, top, width, height)
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.color.rgb = border if border else color
    if border:
        sh.line.width = Pt(0.75)
    return sh


def add_rounded_rect(slide, left, top, width, height,
                     fill: RGBColor, border: RGBColor = None):
    sh = slide.shapes.add_shape(5, left, top, width, height)   # 5 = ROUNDED_RECTANGLE
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if border:
        sh.line.color.rgb = border
        sh.line.width = Pt(0.75)
    else:
        sh.line.color.rgb = fill
    return sh


def split_citations(text: str):
    segs, last = [], 0
    for m in BIBLE_REF.finditer(text):
        s, e = m.start(), m.end()
        if s > last:
            segs.append((text[last:s], False))
        segs.append((text[s:e], True))
        last = e
    if last < len(text):
        segs.append((text[last:], False))
    return segs or [(text, False)]


def add_rich_para(tf, text: str, font_size, theme: Theme,
                  font_name=FONT_SANS, bullet=False, first=False):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = PP_ALIGN.LEFT
    p.space_before = Pt(2)
    p.space_after = Pt(2)
    full = ("  •  " if bullet else "") + text
    for seg, is_cit in split_citations(full):
        if not seg:
            continue
        run = p.add_run()
        run.text = seg
        run.font.name = font_name
        run.font.size = font_size
        run.font.bold = is_cit
        run.font.color.rgb = theme.citation if is_cit else theme.body_text


def _hora_number(title: str) -> str:
    m = re.search(r'\d+', title)
    return f"HORA {m.group()}" if m else title[:10]


# ══════════════════════════════════════════════════════════════════
#  LAYOUT 1: dark_bar
#  Fondo oscuro | Barra full-width en el tope | Texto grande
# ══════════════════════════════════════════════════════════════════

def cover_dark_bar(prs, title, subtitle, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.16), theme.accent)
    add_rect(slide, 0, SLIDE_H - Inches(0.16), SLIDE_W, Inches(0.16), theme.accent)
    add_rect(slide, 0, Inches(2.3), SLIDE_W, Inches(2.9), theme.panel)
    add_rect(slide, Inches(0.7), Inches(2.3), Inches(11.93), Inches(0.04), theme.accent)
    add_rect(slide, Inches(0.7), Inches(5.2), Inches(11.93), Inches(0.04), theme.accent)

    tb = slide.shapes.add_textbox(Inches(0.5), Inches(2.45), Inches(12.33), Inches(1.8))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = title
    r.font.name = FONT_SERIF; r.font.size = Pt(36); r.font.bold = True
    r.font.color.rgb = theme.title_text

    tb2 = slide.shapes.add_textbox(Inches(0.5), Inches(4.6), Inches(12.33), Inches(0.7))
    p2 = tb2.text_frame.paragraphs[0]; p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run(); r2.text = subtitle
    r2.font.name = FONT_SANS; r2.font.size = Pt(16); r2.font.italic = True
    r2.font.color.rgb = theme.muted


def section_dark_bar(prs, title, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.1), theme.accent)
    add_rect(slide, 0, SLIDE_H - Inches(0.1), SLIDE_W, Inches(0.1), theme.accent)
    add_rect(slide, 0, Inches(2.6), SLIDE_W, Inches(2.3), theme.panel)
    add_rect(slide, Inches(0.7), Inches(2.6), Inches(11.93), Inches(0.04), theme.accent)
    add_rect(slide, Inches(0.7), Inches(4.9), Inches(11.93), Inches(0.04), theme.accent)

    tb = slide.shapes.add_textbox(Inches(0.5), Inches(2.75), Inches(12.33), Inches(2.1))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = title
    r.font.name = FONT_SERIF; r.font.size = Pt(32); r.font.bold = True
    r.font.color.rgb = theme.title_text


def content_dark_bar(prs, hora_title, paragraphs, theme, continued=False, cfg=None):
    cfg = cfg or LAYOUT_CONFIG["dark_bar"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)

    TBAR_H = Inches(1.2)
    add_rect(slide, 0, 0, SLIDE_W, TBAR_H, theme.panel)
    add_rect(slide, 0, TBAR_H - Inches(0.04), SLIDE_W, Inches(0.04), theme.accent)
    add_rect(slide, 0, SLIDE_H - Inches(0.07), SLIDE_W, Inches(0.07), theme.accent)

    suffix = "  (cont.)" if continued else ""
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.15),
                                  Inches(12.33), TBAR_H - Inches(0.2))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = hora_title + suffix
    r.font.name = FONT_SERIF; r.font.size = cfg["title_pt"]
    r.font.bold = True; r.font.color.rgb = theme.title_text

    cb = slide.shapes.add_textbox(Inches(0.5), TBAR_H + Inches(0.2),
                                  Inches(12.33), Inches(5.9))
    ctf = cb.text_frame; ctf.word_wrap = True
    ctf.margin_left = Inches(0.05); ctf.margin_right = Inches(0.05)
    first = True
    for (text, is_bullet) in paragraphs:
        if not text.strip(): continue
        add_rich_para(ctf, text, cfg["body_pt"], theme,
                      font_name=FONT_SANS, bullet=is_bullet, first=first)
        first = False


# ══════════════════════════════════════════════════════════════════
#  LAYOUT 2: light_card
#  Fondo claro | Badge "HORA X" pill arriba-izq | Tarjeta de contenido
#  Inspirado en la presentación de referencia analizada
# ══════════════════════════════════════════════════════════════════

def _draw_hora_badge(slide, hora_label: str, theme: Theme,
                     left=Inches(0.5), top=Inches(0.38)):
    badge_w, badge_h = Inches(1.05), Inches(0.30)
    add_rounded_rect(slide, left, top, badge_w, badge_h, fill=theme.accent)
    tb = slide.shapes.add_textbox(left, top, badge_w, badge_h)
    tf = tb.text_frame; tf.word_wrap = False
    tf.margin_top = Pt(1); tf.margin_bottom = Pt(1)
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = hora_label
    r.font.name = FONT_SANS; r.font.size = Pt(10)
    r.font.bold = True; r.font.color.rgb = WHITE


def cover_light_card(prs, title, subtitle, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)

    # Panel izquierdo coloreado
    add_rect(slide, 0, 0, Inches(5.3), SLIDE_H, theme.accent)
    # Círculo decorativo sobre el panel
    circ = slide.shapes.add_shape(9, Inches(0.6), Inches(1.5), Inches(3.8), Inches(3.8))
    circ.fill.solid(); circ.fill.fore_color.rgb = WHITE
    circ.line.color.rgb = theme.accent
    tb_c = slide.shapes.add_textbox(Inches(0.8), Inches(2.5), Inches(3.4), Inches(2.0))
    tf_c = tb_c.text_frame; tf_c.word_wrap = True
    pc = tf_c.paragraphs[0]; pc.alignment = PP_ALIGN.CENTER
    rc = pc.add_run(); rc.text = "ESTUDIO\nBÍBLICO"
    rc.font.name = FONT_TITLE_LC; rc.font.size = Pt(22)
    rc.font.bold = True; rc.font.color.rgb = theme.accent

    # Título en panel derecho
    tb = slide.shapes.add_textbox(Inches(5.8), Inches(2.0), Inches(7.0), Inches(2.5))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    r = p.add_run(); r.text = title
    r.font.name = FONT_TITLE_LC; r.font.size = Pt(34)
    r.font.bold = True; r.font.color.rgb = theme.title_text

    add_rect(slide, Inches(5.8), Inches(4.65), Inches(6.5), Inches(0.05), theme.accent)

    tb2 = slide.shapes.add_textbox(Inches(5.8), Inches(4.85), Inches(7.0), Inches(0.8))
    p2 = tb2.text_frame.paragraphs[0]
    r2 = p2.add_run(); r2.text = subtitle
    r2.font.name = FONT_SANS; r2.font.size = Pt(15)
    r2.font.italic = True; r2.font.color.rgb = theme.muted


def section_light_card(prs, title, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), theme.accent)
    tb = slide.shapes.add_textbox(Inches(1.0), Inches(2.5), Inches(11.33), Inches(2.0))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = title
    r.font.name = FONT_TITLE_LC; r.font.size = Pt(32)
    r.font.bold = True; r.font.color.rgb = theme.title_text
    add_rect(slide, Inches(4.5), Inches(5.1), Inches(4.33), Inches(0.05), theme.accent)


def content_light_card(prs, hora_title, paragraphs, theme, continued=False, cfg=None):
    cfg = cfg or LAYOUT_CONFIG["light_card"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.06), theme.accent)

    hora_label = _hora_number(hora_title)
    _draw_hora_badge(slide, hora_label, theme, left=Inches(0.5), top=Inches(0.3))

    suffix = "  (cont.)" if continued else ""
    clean_title = re.sub(r'^HORA\s*[#"\d\s]+', "", hora_title).strip() or hora_title
    tb = slide.shapes.add_textbox(Inches(1.75), Inches(0.22), Inches(11.0), Inches(0.75))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    r = p.add_run(); r.text = clean_title + suffix
    r.font.name = FONT_TITLE_LC; r.font.size = cfg["title_pt"]
    r.font.bold = True; r.font.color.rgb = theme.title_text

    add_rect(slide, Inches(0.5), Inches(1.1), Inches(12.33), Inches(0.04), theme.accent)

    CARD_L = Inches(0.5);  CARD_T = Inches(1.25)
    CARD_W = Inches(12.33); CARD_H = Inches(6.0)
    # Borde sutil: ligeramente más oscuro que el panel de la tarjeta
    ph = str(theme.panel)   # RGBColor es str hexadecimal "RRGGBB"
    pr, pg, pb = int(ph[0:2],16), int(ph[2:4],16), int(ph[4:6],16)
    light_border = rgb(max(0, pr-30), max(0, pg-30), max(0, pb-30))
    add_rounded_rect(slide, CARD_L, CARD_T, CARD_W, CARD_H,
                     fill=theme.panel, border=light_border)

    cb = slide.shapes.add_textbox(CARD_L + Inches(0.25), CARD_T + Inches(0.2),
                                  CARD_W - Inches(0.5), CARD_H - Inches(0.35))
    ctf = cb.text_frame; ctf.word_wrap = True
    ctf.margin_left = Inches(0.05); ctf.margin_right = Inches(0.05)
    first = True
    for (text, is_bullet) in paragraphs:
        if not text.strip(): continue
        add_rich_para(ctf, text, cfg["body_pt"], theme,
                      font_name=FONT_SANS, bullet=is_bullet, first=first)
        first = False


# ══════════════════════════════════════════════════════════════════
#  LAYOUT 3: sidebar
#  Fondo blanco | Sidebar izquierdo con HORA + título | Contenido a la derecha
# ══════════════════════════════════════════════════════════════════

SIDEBAR_W = Inches(3.5)
CONTENT_X = Inches(3.85)
CONTENT_W = Inches(9.0)


def cover_sidebar(prs, title, subtitle, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, SIDEBAR_W, SLIDE_H, theme.panel)
    circ = slide.shapes.add_shape(9, Inches(0.4), Inches(1.8), Inches(2.5), Inches(2.5))
    circ.fill.solid(); circ.fill.fore_color.rgb = theme.accent
    circ.line.color.rgb = theme.panel
    tb_s = slide.shapes.add_textbox(Inches(0.25), Inches(5.0), Inches(3.0), Inches(1.5))
    tf_s = tb_s.text_frame; tf_s.word_wrap = True
    ps = tf_s.paragraphs[0]
    rs = ps.add_run(); rs.text = "ESTUDIO BÍBLICO\nANTIGUO TESTAMENTO"
    rs.font.name = FONT_SANS; rs.font.size = Pt(12)
    rs.font.color.rgb = theme.muted

    tb = slide.shapes.add_textbox(CONTENT_X, Inches(2.2), CONTENT_W, Inches(2.5))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = title
    r.font.name = FONT_TITLE_LC; r.font.size = Pt(38)
    r.font.bold = True; r.font.color.rgb = theme.title_text

    add_rect(slide, CONTENT_X, Inches(5.0), Inches(7.0), Inches(0.05), theme.panel)

    tb2 = slide.shapes.add_textbox(CONTENT_X, Inches(5.2), CONTENT_W, Inches(0.8))
    p2 = tb2.text_frame.paragraphs[0]
    r2 = p2.add_run(); r2.text = subtitle
    r2.font.name = FONT_SANS; r2.font.size = Pt(15)
    r2.font.italic = True; r2.font.color.rgb = theme.muted


def section_sidebar(prs, title, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, SIDEBAR_W, SLIDE_H, theme.panel)
    tb = slide.shapes.add_textbox(CONTENT_X, Inches(2.8), CONTENT_W, Inches(2.0))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    r = p.add_run(); r.text = title
    r.font.name = FONT_TITLE_LC; r.font.size = Pt(32)
    r.font.bold = True; r.font.color.rgb = theme.title_text
    add_rect(slide, CONTENT_X, Inches(5.1), Inches(7.0), Inches(0.05), theme.panel)


def content_sidebar(prs, hora_title, paragraphs, theme, continued=False, cfg=None):
    cfg = cfg or LAYOUT_CONFIG["sidebar"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)

    # ── Sidebar ──────────────────────────────────────────────────
    add_rect(slide, 0, 0, SIDEBAR_W, SLIDE_H, theme.panel)

    hora_label = _hora_number(hora_title)
    tb_h = slide.shapes.add_textbox(Inches(0.2), Inches(0.4), Inches(3.0), Inches(0.38))
    ph = tb_h.text_frame.paragraphs[0]
    rh = ph.add_run(); rh.text = hora_label
    rh.font.name = FONT_SANS; rh.font.size = Pt(11)
    rh.font.bold = True; rh.font.color.rgb = theme.muted

    suffix = "  (cont.)" if continued else ""
    clean_title = re.sub(r'^HORA\s*[#"\d\s]+', "", hora_title).strip() or hora_title
    tb_t = slide.shapes.add_textbox(Inches(0.2), Inches(0.88), Inches(3.1), Inches(4.5))
    tf_t = tb_t.text_frame; tf_t.word_wrap = True
    pt_ = tf_t.paragraphs[0]
    rt = pt_.add_run(); rt.text = clean_title + suffix
    rt.font.name = FONT_TITLE_LC; rt.font.size = cfg["title_pt"]
    rt.font.bold = True; rt.font.color.rgb = theme.title_text

    add_rect(slide, Inches(0.2), Inches(5.7), Inches(2.8), Inches(0.04), theme.muted)

    # Número de HORA grande y sutil al fondo del sidebar
    tb_n = slide.shapes.add_textbox(Inches(0.1), Inches(5.8), Inches(3.3), Inches(1.5))
    pn = tb_n.text_frame.paragraphs[0]; pn.alignment = PP_ALIGN.RIGHT
    rn = pn.add_run()
    m = re.search(r'\d+', hora_title)
    rn.text = m.group() if m else ""
    rn.font.name = FONT_SERIF; rn.font.size = Pt(72)
    rn.font.bold = True; rn.font.color.rgb = theme.muted

    # ── Línea divisoria y área de contenido ──────────────────────
    add_rect(slide, SIDEBAR_W - Inches(0.02), 0, Inches(0.02), SLIDE_H, theme.accent)

    cb = slide.shapes.add_textbox(CONTENT_X, Inches(0.35), CONTENT_W, Inches(6.9))
    ctf = cb.text_frame; ctf.word_wrap = True
    ctf.margin_left = Inches(0.1); ctf.margin_right = Inches(0.05)
    first = True
    for (text, is_bullet) in paragraphs:
        if not text.strip(): continue
        add_rich_para(ctf, text, cfg["body_pt"], theme,
                      font_name=FONT_SANS, bullet=is_bullet, first=first)
        first = False


# ══════════════════════════════════════════════════════════════════
#  LAYOUT 4: minimal
#  Fondo claro | Barra vertical izquierda | Tipografía editorial limpia
# ══════════════════════════════════════════════════════════════════

MINIMAL_BAR_W = Inches(0.12)
MINIMAL_L     = Inches(0.45)
MINIMAL_TW    = Inches(12.5)


def cover_minimal(prs, title, subtitle, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, MINIMAL_BAR_W, SLIDE_H, theme.accent)

    # Texto fantasma grande como elemento de fondo
    tb_bg = slide.shapes.add_textbox(Inches(1.0), Inches(0.5), Inches(11.5), Inches(3.5))
    tf_bg = tb_bg.text_frame
    p_bg = tf_bg.paragraphs[0]; p_bg.alignment = PP_ALIGN.CENTER
    r_bg = p_bg.add_run(); r_bg.text = "LIBROS\nHISTÓRICOS"
    r_bg.font.name = FONT_SERIF; r_bg.font.size = Pt(90)
    r_bg.font.bold = True; r_bg.font.color.rgb = theme.panel

    tb_cat = slide.shapes.add_textbox(MINIMAL_L, Inches(1.5), Inches(4.0), Inches(0.4))
    p_cat = tb_cat.text_frame.paragraphs[0]
    r_cat = p_cat.add_run(); r_cat.text = "ESTUDIO BÍBLICO"
    r_cat.font.name = FONT_SANS; r_cat.font.size = Pt(12)
    r_cat.font.bold = True; r_cat.font.color.rgb = theme.accent

    tb = slide.shapes.add_textbox(MINIMAL_L, Inches(2.1), Inches(10.0), Inches(2.5))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = title.replace("\n", " — ")
    r.font.name = FONT_SERIF; r.font.size = Pt(44)
    r.font.bold = True; r.font.color.rgb = theme.title_text

    add_rect(slide, MINIMAL_L, Inches(4.85), Inches(5.0), Inches(0.05), theme.accent)

    tb2 = slide.shapes.add_textbox(MINIMAL_L, Inches(5.1), Inches(8.0), Inches(0.7))
    p2 = tb2.text_frame.paragraphs[0]
    r2 = p2.add_run(); r2.text = subtitle
    r2.font.name = FONT_SANS; r2.font.size = Pt(15)
    r2.font.italic = True; r2.font.color.rgb = theme.muted

    add_rect(slide, 0, SLIDE_H - Inches(0.25), SLIDE_W, Inches(0.25), theme.accent)


def section_minimal(prs, title, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, MINIMAL_BAR_W, SLIDE_H, theme.accent)

    m = re.search(r'\d+', title)
    if m:
        tb_n = slide.shapes.add_textbox(Inches(8.0), Inches(0.5), Inches(5.0), Inches(5.0))
        pn = tb_n.text_frame.paragraphs[0]; pn.alignment = PP_ALIGN.RIGHT
        rn = pn.add_run(); rn.text = m.group()
        rn.font.name = FONT_SERIF; rn.font.size = Pt(180)
        rn.font.bold = True; rn.font.color.rgb = theme.panel

    tb = slide.shapes.add_textbox(MINIMAL_L, Inches(2.8), Inches(10.0), Inches(2.0))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = title
    r.font.name = FONT_SERIF; r.font.size = Pt(34)
    r.font.bold = True; r.font.color.rgb = theme.title_text
    add_rect(slide, MINIMAL_L, Inches(5.1), Inches(7.0), Inches(0.05), theme.accent)


def content_minimal(prs, hora_title, paragraphs, theme, continued=False, cfg=None):
    cfg = cfg or LAYOUT_CONFIG["minimal"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, theme.bg)
    add_rect(slide, 0, 0, MINIMAL_BAR_W, SLIDE_H, theme.accent)

    hora_label = _hora_number(hora_title)
    suffix = "  (cont.)" if continued else ""
    tb_h = slide.shapes.add_textbox(MINIMAL_L, Inches(0.3), Inches(3.0), Inches(0.38))
    ph = tb_h.text_frame.paragraphs[0]
    rh = ph.add_run(); rh.text = hora_label + suffix
    rh.font.name = FONT_SANS; rh.font.size = Pt(11)
    rh.font.bold = True; rh.font.color.rgb = theme.accent

    # Número decorativo sutil esquina superior derecha
    m = re.search(r'\d+', hora_title)
    if m:
        tb_n = slide.shapes.add_textbox(Inches(9.5), Inches(0.0), Inches(3.7), Inches(2.2))
        pn = tb_n.text_frame.paragraphs[0]; pn.alignment = PP_ALIGN.RIGHT
        rn = pn.add_run(); rn.text = m.group()
        rn.font.name = FONT_SERIF; rn.font.size = Pt(90)
        rn.font.bold = True; rn.font.color.rgb = theme.panel

    clean_title = re.sub(r'^HORA\s*[#"\d\s]+', "", hora_title).strip() or hora_title
    tb = slide.shapes.add_textbox(MINIMAL_L, Inches(0.75), Inches(10.5), Inches(1.1))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = clean_title
    r.font.name = FONT_SERIF; r.font.size = cfg["title_pt"]
    r.font.bold = True; r.font.color.rgb = theme.title_text

    add_rect(slide, MINIMAL_L, Inches(1.92), Inches(12.5), Inches(0.04), theme.accent)

    cb = slide.shapes.add_textbox(MINIMAL_L, Inches(2.1), MINIMAL_TW, Inches(5.2))
    ctf = cb.text_frame; ctf.word_wrap = True
    ctf.margin_left = Inches(0.02); ctf.margin_right = Inches(0.05)
    first = True
    for (text, is_bullet) in paragraphs:
        if not text.strip(): continue
        add_rich_para(ctf, text, cfg["body_pt"], theme,
                      font_name=FONT_SANS, bullet=is_bullet, first=first)
        first = False


# ══════════════════════════════════════════════════════════════════
#  DESPACHO DE FUNCIONES POR LAYOUT
# ══════════════════════════════════════════════════════════════════

LAYOUT_MAKERS = {
    "dark_bar":   (cover_dark_bar,   section_dark_bar,   content_dark_bar),
    "light_card": (cover_light_card, section_light_card, content_light_card),
    "sidebar":    (cover_sidebar,    section_sidebar,    content_sidebar),
    "minimal":    (cover_minimal,    section_minimal,    content_minimal),
}


# ══════════════════════════════════════════════════════════════════
#  PARSEO DEL DOCUMENTO WORD
# ══════════════════════════════════════════════════════════════════

def parse_doc(path: str) -> list:
    doc = Document(path)
    sections, current = [], None

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        is_bullet = para.style.name == "List Paragraph"

        if re.match(r'^HORA\s*[#"\d]', text, re.IGNORECASE):
            if current:
                sections.append(current)
            current = {"title": text, "paragraphs": []}
        elif current is None:
            current = {
                "title": "INTRODUCCIÓN GENERAL A LOS LIBROS HISTÓRICOS",
                "paragraphs": [],
            }
            current["paragraphs"].append({"text": text, "bullet": is_bullet})
        else:
            current["paragraphs"].append({"text": text, "bullet": is_bullet})

    if current:
        sections.append(current)
    return sections


def chunk_paragraphs(paragraphs: list, max_chars: int) -> list:
    chunks, current_chunk, current_chars = [], [], 0
    for p in paragraphs:
        length = len(p["text"])
        if current_chars + length > max_chars and current_chunk:
            chunks.append(current_chunk)
            current_chunk, current_chars = [], 0
        current_chunk.append(p)
        current_chars += length
    if current_chunk:
        chunks.append(current_chunk)
    return chunks or [[]]


# ══════════════════════════════════════════════════════════════════
#  FUNCIÓN PRINCIPAL
# ══════════════════════════════════════════════════════════════════

def _make_cfg(theme: Theme, title_size, content_size) -> dict:
    """Devuelve un cfg listo para un tema, con overrides de tamaño aplicados."""
    cfg = dict(LAYOUT_CONFIG[theme.layout])
    if title_size is not None:
        cfg["title_pt"] = Pt(title_size)
    if content_size is not None:
        cfg["body_pt"] = Pt(content_size)
    return cfg


def convert(doc_path: str, out_path: str,
            cover_title:    str = "PLAN DE CLASES\nLIBROS HISTÓRICOS",
            cover_subtitle: str = "Estudio Bíblico · Antiguo Testamento",
            theme_name:     str = "navy_gold",
            title_size:     float = None,
            content_size:   float = None,
            rotate_themes:  list = None):
    """
    rotate_themes: lista de nombres de temas para ciclar por HORA.
                   Si None, todas las secciones usan theme_name.
    """
    # ── Tema principal (portada y fallback) ───────────────────────
    cover_theme = THEMES.get(theme_name)
    if cover_theme is None:
        raise ValueError(f"Tema '{theme_name}' desconocido. Disponibles: {list(THEMES)}")

    # ── Construir lista de rotación ───────────────────────────────
    if rotate_themes:
        bad = [n for n in rotate_themes if n not in THEMES]
        if bad:
            raise ValueError(f"Temas desconocidos en rotación: {bad}")
        rotation = [THEMES[n] for n in rotate_themes]
    else:
        rotation = None   # sin rotación → tema único

    if rotation:
        print(f"  Portada: {cover_theme.name}")
        print(f"  Rotación: {' → '.join(t.name for t in rotation)}")
        print(f"  título {Pt(title_size).pt:.0f}pt  cuerpo {Pt(content_size).pt:.0f}pt"
              if title_size and content_size else "")
    else:
        cfg0 = _make_cfg(cover_theme, title_size, content_size)
        print(f"  Tema: {cover_theme.name}  |  Layout: {cover_theme.layout}  "
              f"|  título {cfg0['title_pt'].pt:.0f}pt  cuerpo {cfg0['body_pt'].pt:.0f}pt")

    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    # ── Portada ───────────────────────────────────────────────────
    fn_cover_f = LAYOUT_MAKERS[cover_theme.layout][0]
    fn_cover_f(prs, cover_title, cover_subtitle, cover_theme)

    # ── Secciones ─────────────────────────────────────────────────
    hora_index = 0   # contador de secciones con contenido (para rotar)

    for section in parse_doc(doc_path):
        title      = section["title"]
        paragraphs = section["paragraphs"]

        # Seleccionar tema de esta sección
        if rotation:
            theme = rotation[hora_index % len(rotation)]
            hora_index += 1
        else:
            theme = cover_theme

        cfg = _make_cfg(theme, title_size, content_size)
        _, fn_section, fn_content = LAYOUT_MAKERS[theme.layout]

        if not paragraphs:
            fn_section(prs, title, theme)
            continue

        for idx, chunk in enumerate(chunk_paragraphs(paragraphs, cfg["max_chars"])):
            fn_content(prs, title, [(p["text"], p["bullet"]) for p in chunk],
                       theme, continued=(idx > 0), cfg=cfg)

    prs.save(out_path)
    print(f"  ✓ {out_path}  ({len(list(prs.slides))} diapositivas)")


# ══════════════════════════════════════════════════════════════════
#  CLI
# ══════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Convierte .docx a PowerPoint con múltiples layouts y temas."
    )
    parser.add_argument("input",  help="Archivo Word (.docx)")
    parser.add_argument("output", help="Archivo PowerPoint de salida (.pptx)")
    parser.add_argument(
        "--theme", "-t", default="navy_gold",
        choices=list(THEMES), help="Tema visual (default: navy_gold)",
    )
    parser.add_argument("--title",    default="PLAN DE CLASES\nLIBROS HISTÓRICOS")
    parser.add_argument("--subtitle", default="Estudio Bíblico · Antiguo Testamento")
    parser.add_argument(
        "--title-size", type=float, default=None, metavar="PT",
        help="Tamaño del título en puntos (ej. 38). Sobreescribe el default del layout.",
    )
    parser.add_argument(
        "--content-size", type=float, default=None, metavar="PT",
        help="Tamaño del texto de contenido en puntos (ej. 32). Sobreescribe el default del layout.",
    )
    parser.add_argument(
        "--all-themes", action="store_true",
        help="Genera una versión con CADA tema disponible",
    )
    parser.add_argument(
        "--rotate-themes", action="store_true",
        help="Rota automáticamente por todos los temas: cada HORA usa un estilo diferente.",
    )
    parser.add_argument(
        "--rotate-list", nargs="+", metavar="TEMA", choices=list(THEMES),
        help="Lista de temas a rotar (ej. --rotate-list navy_gold light_blue sidebar_teal). "
             "Implica --rotate-themes.",
    )
    args = parser.parse_args()

    # Determinar lista de rotación
    rotation = None
    if args.rotate_list:
        rotation = args.rotate_list
    elif args.rotate_themes:
        rotation = list(THEMES.keys())   # todos los temas en orden

    if args.all_themes:
        import os
        base, ext = os.path.splitext(args.output)
        for name in THEMES:
            out = f"{base}_{name}{ext}"
            print(f"\nGenerando '{name}'...")
            convert(args.input, out, args.title, args.subtitle, name,
                    args.title_size, args.content_size)
    else:
        print(f"\nGenerando presentación...")
        convert(args.input, args.output, args.title, args.subtitle, args.theme,
                args.title_size, args.content_size, rotation)

    print("\nListo.")


if __name__ == "__main__":
    main()
