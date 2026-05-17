"""
Build MODULO_1_presentation_v2.pptx from the HTML deck content,
using the POLIMI_GSOM Template PPT.pptx as base and Söhne fonts.
"""
import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

TEMPLATE = r"C:\Users\Luca\Desktop\Marangoni Polimi\POLIMI_GSOM Template PPT.pptx"
OUT = r"C:\Users\Luca\Desktop\Marangoni Polimi\MODULO_1_presentation_v2.pptx"

# --- Design tokens ---
INK = RGBColor(0x18, 0x18, 0x18)
INK_MUTE = RGBColor(0x80, 0x80, 0x80)
INK_2 = RGBColor(0x42, 0x42, 0x42)
PAPER = RGBColor(0xFF, 0xFF, 0xFF)
PAPER_2 = RGBColor(0xF6, 0xF1, 0xE8)   # cream
PAPER_3 = RGBColor(0xEE, 0xEB, 0xE3)   # paper3
ROSSO = RGBColor(0xB2, 0x3C, 0x25)     # template red
GOLD = RGBColor(0xE8, 0xC9, 0xA1)
RULE = RGBColor(0xC9, 0xC4, 0xBA)

# Fonts (must match OTF family names)
FONT_DISPLAY = "Söhne Halbfett"   # for big titles
FONT_DISPLAY_IT = "Söhne BuchKursiv"
FONT_BODY = "Söhne Buch"
FONT_BODY_BOLD = "Söhne Halbfett"
FONT_BODY_IT = "Söhne BuchKursiv"
FONT_MONO = "Söhne Schmal Kräftig"  # used for eyebrows / chrome

# Slide dim: 13.333 x 7.5 inches
SW = Inches(13.333)
SH = Inches(7.5)

# Standard margins
MX = Inches(0.6)
MY = Inches(0.5)


def remove_all_slides(prs):
    """Remove all existing slides."""
    sldIdLst = prs.slides._sldIdLst
    slide_ids = list(sldIdLst)
    for sldId in slide_ids:
        rId = sldId.get(qn("r:id"))
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
        sldIdLst.remove(sldId)


def add_slide(prs, layout_idx=0, bg_color=None):
    """Add a blank slide, optionally set background fill."""
    layout = prs.slide_layouts[layout_idx]
    slide = prs.slides.add_slide(layout)
    if bg_color is not None:
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = bg_color
    return slide


def add_text(slide, left, top, width, height, text,
             font=FONT_BODY, size=14, color=INK,
             bold=False, italic=False, align="left", anchor="top",
             line_spacing=1.25, letter_spacing=None, uppercase=False):
    """Add a single-paragraph text box."""
    tx = slide.shapes.add_textbox(left, top, width, height)
    tf = tx.text_frame
    tf.word_wrap = True
    tf.margin_left = Emu(0)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    if anchor == "middle":
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    elif anchor == "bottom":
        tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    else:
        tf.vertical_anchor = MSO_ANCHOR.TOP
    p = tf.paragraphs[0]
    if align == "center":
        p.alignment = PP_ALIGN.CENTER
    elif align == "right":
        p.alignment = PP_ALIGN.RIGHT
    else:
        p.alignment = PP_ALIGN.LEFT
    p.line_spacing = line_spacing
    r = p.add_run()
    r.text = text.upper() if uppercase else text
    r.font.name = font
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.font.bold = bold
    r.font.italic = italic
    if letter_spacing is not None:
        # Letter spacing in hundredths of a point
        rPr = r._r.get_or_add_rPr()
        rPr.set('spc', str(int(letter_spacing * 100)))
    return tx


def add_rich(slide, left, top, width, height, runs,
             align="left", anchor="top", line_spacing=1.25):
    """Add a text box with multiple runs.
    runs: list of dicts {text, font, size, color, bold, italic, break_before(bool)}
    """
    tx = slide.shapes.add_textbox(left, top, width, height)
    tf = tx.text_frame
    tf.word_wrap = True
    tf.margin_left = Emu(0); tf.margin_right = Emu(0)
    tf.margin_top = Emu(0); tf.margin_bottom = Emu(0)
    if anchor == "middle": tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    elif anchor == "bottom": tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    p = tf.paragraphs[0]
    if align == "center": p.alignment = PP_ALIGN.CENTER
    elif align == "right": p.alignment = PP_ALIGN.RIGHT
    p.line_spacing = line_spacing
    for i, rd in enumerate(runs):
        if rd.get("break_before") and i > 0:
            p = tf.add_paragraph()
            if align == "center": p.alignment = PP_ALIGN.CENTER
            elif align == "right": p.alignment = PP_ALIGN.RIGHT
            p.line_spacing = line_spacing
        r = p.add_run()
        r.text = rd["text"]
        r.font.name = rd.get("font", FONT_BODY)
        r.font.size = Pt(rd.get("size", 14))
        r.font.color.rgb = rd.get("color", INK)
        r.font.bold = rd.get("bold", False)
        r.font.italic = rd.get("italic", False)
    return tx


def add_rect(slide, left, top, width, height, fill=None, line=None, line_w=0):
    """Add a rectangle shape."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.shadow.inherit = False
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(line_w) if line_w else Pt(0.5)
    # Remove text
    shape.text_frame.text = ""
    return shape


def add_line(slide, x1, y1, x2, y2, color=RULE, width=0.5):
    line = slide.shapes.add_connector(1, x1, y1, x2-x1+x1, y2-y1+y1)
    line.line.color.rgb = color
    line.line.width = Pt(width)
    return line


def add_hline(slide, left, top, width, color=RULE, width_pt=0.5):
    """Horizontal line as a thin rectangle."""
    return add_rect(slide, left, top, width, Emu(int(width_pt * 9525)), fill=color)


# --- Chrome (top/bottom) ---
def add_chrome(slide, crest_left="PoliMi × Marangoni", crest_right="",
               foot_left="", foot_right="",
               on_dark=False, on_rosso=False):
    mute = RGBColor(0xFF, 0xFF, 0xFF) if (on_dark or on_rosso) else INK_MUTE
    text_main = PAPER if (on_dark or on_rosso) else INK
    # Top chrome
    # Crest left — italic × accent inside
    runs = []
    parts = crest_left.split("×")
    if len(parts) == 2:
        runs = [
            {"text": parts[0].strip() + " ", "font": FONT_DISPLAY, "size": 11,
             "color": text_main, "italic": False},
            {"text": "×", "font": FONT_DISPLAY_IT, "size": 11,
             "color": ROSSO if not (on_dark or on_rosso) else GOLD if on_dark else PAPER,
             "italic": True},
            {"text": " " + parts[1].strip(), "font": FONT_DISPLAY, "size": 11,
             "color": text_main},
        ]
        add_rich(slide, MX, Inches(0.22), Inches(5), Inches(0.3), runs)
    else:
        add_text(slide, MX, Inches(0.22), Inches(5), Inches(0.3), crest_left,
                 font=FONT_DISPLAY, size=11, color=text_main)
    # right
    add_text(slide, Inches(6.5), Inches(0.25), SW - Inches(6.5) - MX, Inches(0.28),
             crest_right, font=FONT_MONO, size=8, color=mute,
             align="right", uppercase=True, letter_spacing=2)

    # Bottom chrome
    add_hline(slide, MX, SH - Inches(0.55), SW - 2*MX,
              color=RGBColor(0xFF,0xFF,0xFF) if (on_dark or on_rosso) else RULE,
              width_pt=0.5)
    add_text(slide, MX, SH - Inches(0.48), Inches(6), Inches(0.28), foot_left,
             font=FONT_MONO, size=8, color=mute,
             uppercase=True, letter_spacing=2)
    add_text(slide, Inches(6.5), SH - Inches(0.48), SW - Inches(6.5) - MX, Inches(0.28),
             foot_right, font=FONT_MONO, size=8, color=mute,
             align="right", uppercase=True, letter_spacing=2)


# Helper: italic-accent split for titles like "Quanti dei … <span>meno di 14 anni</span> oggi?"
def title_block(slide, left, top, width, segments, base_size=36, base_font=FONT_DISPLAY,
                color=INK, italic_color=None, line_spacing=0.98):
    """segments: list of (text, kind) where kind ∈ 'r'(reg),'i'(italic-accent),'b'(bold)"""
    italic_color = italic_color if italic_color else ROSSO
    runs = []
    for txt, kind in segments:
        if kind == "i":
            runs.append({"text": txt, "font": FONT_DISPLAY_IT, "size": base_size,
                         "color": italic_color, "italic": True})
        elif kind == "b":
            runs.append({"text": txt, "font": FONT_DISPLAY, "size": base_size,
                         "color": color, "bold": True})
        elif kind == "br":
            runs.append({"text": "", "font": base_font, "size": base_size,
                         "color": color, "break_before": True})
        else:
            runs.append({"text": txt, "font": base_font, "size": base_size,
                         "color": color})
    return add_rich(slide, left, top, width, Inches(3), runs, line_spacing=line_spacing)


def eyebrow(slide, left, top, width, text, on_dark=False):
    color = RGBColor(0xFF, 0xFF, 0xFF) if on_dark else INK_MUTE
    return add_text(slide, left, top, width, Inches(0.25), text,
                    font=FONT_MONO, size=9, color=color,
                    uppercase=True, letter_spacing=2)


def source_line(slide, left, top, width, text, on_dark=False):
    color = RGBColor(0xFF,0xFF,0xFF) if on_dark else INK_MUTE
    return add_text(slide, left, top, width, Inches(0.4), text,
                    font=FONT_MONO, size=7.5, color=color,
                    uppercase=True, letter_spacing=2, line_spacing=1.3)


# ============================================================
# SLIDE BUILDERS
# ============================================================

def slide_01_cover(prs):
    s = add_slide(prs, 0, INK)
    # Chrome
    add_chrome(s, "PoliMi × Marangoni", "Modulo 1 / 4 · Team Edition",
               "Edition · April 2026", "N° 001 / 028", on_dark=True)
    # Left: eyebrow + huge title
    eyebrow(s, MX, Inches(2.2), Inches(8), "§ 01 — Connessioni Digitali", on_dark=True)
    title_block(s, MX, Inches(2.5), Inches(9),
                [("Digital", "r"), ("\n", "br"), ("Mindset", "r"), (".", "i")],
                base_size=120, base_font=FONT_DISPLAY, color=PAPER, italic_color=GOLD,
                line_spacing=0.9)
    # Right: meta
    rx = Inches(9)
    rtop = Inches(2.8)
    add_hline(s, rx, rtop, Inches(3.7), color=RGBColor(0xFF,0xFF,0xFF), width_pt=0.5)
    add_text(s, rx, rtop + Inches(0.15), Inches(3.7), Inches(1),
             "AI, video e nuove generazioni: come il team Marangoni racconta i corsi alla prossima ondata di studenti.",
             font=FONT_DISPLAY_IT, size=14, color=RGBColor(0xE6,0xE6,0xE6),
             italic=True, line_spacing=1.3)
    # Meta dl
    pairs = [("Audience","Team Marangoni"), ("Durata","2h · 100 min + 20 Q&A"),
             ("Focus","Gen Alpha · YouTube"), ("Edition","2026 / v2")]
    cell_w = Inches(1.8); cell_h = Inches(0.55)
    for i, (k,v) in enumerate(pairs):
        col = i % 2; row = i // 2
        cx = rx + Inches(col * 1.85)
        cy = rtop + Inches(1.4 + row * 0.75)
        add_text(s, cx, cy, cell_w, Inches(0.2), k,
                 font=FONT_MONO, size=7, color=RGBColor(0xCC,0xCC,0xCC),
                 uppercase=True, letter_spacing=2)
        add_text(s, cx, cy + Inches(0.22), cell_w, Inches(0.3), v,
                 font=FONT_BODY, size=10, color=PAPER)


def slide_02_objectives(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 00 · Intro",
               "Modulo 1 · Digital Mindset", "N° 002 / 028")
    eyebrow(s, MX, Inches(1), Inches(8), "Obiettivi della sessione")
    title_block(s, MX, Inches(1.4), Inches(6),
                [("Cosa\nportate ", "r"), ("a casa\n", "i"), ("in 2 ore.", "r")],
                base_size=54, line_spacing=0.95)
    # List right
    items = [
        ("01", "Capire chi è la Gen Alpha e perché entra adesso nella vostra pipeline di admission."),
        ("02", "Riconoscere perché YouTube è la piattaforma #1 per arrivarci, prima di TikTok e Instagram."),
        ("03", "Distinguere networking, discovery ed entertainment per scegliere dove investire."),
        ("04", "Leggere la platform economy: perché serve 'pensare come inserzionista' anche vendendo corsi."),
        ("05", "Avere uno schema mentale che il Modulo 4 trasformerà in stack operativo."),
    ]
    lx = Inches(6.5)
    ly = Inches(1.4)
    row_h = Inches(0.95)
    for i, (n, t) in enumerate(items):
        y = ly + i * row_h
        add_hline(s, lx, y, Inches(6.2), color=INK, width_pt=0.5)
        add_text(s, lx, y + Inches(0.18), Inches(0.6), Inches(0.4), n,
                 font=FONT_MONO, size=10, color=INK_MUTE, letter_spacing=2)
        add_text(s, lx + Inches(0.8), y + Inches(0.16), Inches(5.4), Inches(0.7), t,
                 font=FONT_BODY, size=12, color=INK, line_spacing=1.3)
    add_hline(s, lx, ly + len(items) * row_h, Inches(6.2), color=INK, width_pt=0.5)


def slide_03_question(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "Interactive · alzata di mano",
               "Slide interattiva · 2 min", "N° 003 / 028")
    eyebrow(s, MX, Inches(1), Inches(8), "Punto di partenza — una domanda")
    title_block(s, MX, Inches(1.35), Inches(12.2),
                [("Quanti dei vostri prossimi prospect Foundation hanno ", "r"),
                 ("meno di 14 anni", "i"), (" oggi?", "r")],
                base_size=42, line_spacing=1.0)
    # Three cards
    cards = [("A", "< 10%", "pochi", False),
             ("B", "~ 33%", "un terzo", False),
             ("C", "> 50%", "oltre la metà — risposta corretta", True)]
    card_w = Inches(3.9); card_h = Inches(2.3)
    cy = Inches(4.3); gap = Inches(0.15)
    for i, (lab, num, sub, accent) in enumerate(cards):
        cx = MX + i * (card_w + gap)
        fill = ROSSO if accent else PAPER_3
        text_color = PAPER if accent else INK
        mute_color = RGBColor(0xFF,0xFF,0xFF) if accent else INK_MUTE
        add_rect(s, cx, cy, card_w, card_h, fill=fill,
                 line=INK if not accent else ROSSO, line_w=0.5)
        add_text(s, cx + Inches(0.3), cy + Inches(0.3), card_w, Inches(0.2),
                 f"Opzione · {lab}",
                 font=FONT_MONO, size=9, color=mute_color,
                 uppercase=True, letter_spacing=2)
        add_text(s, cx + Inches(0.3), cy + Inches(0.6), card_w - Inches(0.6), Inches(1.3),
                 num, font=FONT_DISPLAY, size=64, color=text_color, line_spacing=0.95)
        add_text(s, cx + Inches(0.3), cy + card_h - Inches(0.5), card_w - Inches(0.6),
                 Inches(0.35), sub, font=FONT_MONO, size=8, color=mute_color,
                 uppercase=True, letter_spacing=2)


def section_divider(prs, part_num, part_label, title_segs, sub, num_label, foot_right):
    s = add_slide(prs, 0, INK)
    add_chrome(s, "PoliMi × Marangoni", num_label, "≈ 20 min", foot_right, on_dark=True)
    add_text(s, MX, Inches(1.0), Inches(4), Inches(0.3),
             part_label, font=FONT_MONO, size=10,
             color=RGBColor(0xFF,0xFF,0xFF), uppercase=True, letter_spacing=2)
    add_text(s, MX, Inches(1.3), Inches(4), Inches(1),
             part_num, font=FONT_DISPLAY, size=42, color=RGBColor(0xFF,0xFF,0xFF, ))
    title_block(s, MX, Inches(3.0), Inches(12.2), title_segs,
                base_size=90, line_spacing=0.92, color=PAPER, italic_color=GOLD)
    add_text(s, MX, Inches(6.0), Inches(11), Inches(0.6), sub,
             font=FONT_DISPLAY_IT, size=18, color=RGBColor(0xE6,0xE6,0xE6),
             italic=True, line_spacing=1.3)


def slide_div_p1(prs):
    section_divider(prs, "01", "Parte 1",
                    [("Evoluzione\ndei media e ", "r"), ("frammentazione", "i"),
                     ("\ndell'attenzione.", "r")],
                    "Dal news cycle alla scroll culture, passando per il vostro prospect che ha 7-8 secondi di soglia.",
                    "§ 01 / 05", "Parte 1 di 5")


def slide_04_47sec(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 01 · Frammentazione dell'attenzione",
               "Parte 1 · Evoluzione dei media", "N° 004 / 028")
    # Pull quote
    add_rich(s, MX, Inches(0.85), SW - 2*MX, Inches(0.8), [
        {"text": "«", "font": FONT_DISPLAY, "size": 24, "color": ROSSO},
        {"text": "In vent'anni siamo passati da ", "font": FONT_DISPLAY_IT, "size": 16,
         "color": INK_2, "italic": True},
        {"text": "guardare", "font": FONT_DISPLAY_IT, "size": 16, "color": ROSSO,
         "italic": True},
        {"text": " uno schermo per due minuti e mezzo a ", "font": FONT_DISPLAY_IT,
         "size": 16, "color": INK_2, "italic": True},
        {"text": "sbirciarlo", "font": FONT_DISPLAY_IT, "size": 16, "color": ROSSO,
         "italic": True},
        {"text": " per 47 secondi.»  ", "font": FONT_DISPLAY_IT, "size": 16,
         "color": INK_2, "italic": True},
        {"text": "Gloria Mark · UC Irvine × Microsoft Research · 2023",
         "font": FONT_MONO, "size": 8, "color": INK_MUTE},
    ], line_spacing=1.3)
    # Stat hero: big number left, side data right
    eyebrow(s, MX, Inches(1.95), Inches(6), "Il crollo, in tre tappe")
    add_rich(s, MX, Inches(2.3), Inches(7), Inches(2.5), [
        {"text": "47", "font": FONT_DISPLAY, "size": 180, "color": INK},
        {"text": " sec.", "font": FONT_DISPLAY_IT, "size": 48, "color": ROSSO,
         "italic": True},
    ], line_spacing=0.85)
    add_hline(s, MX, Inches(4.6), Inches(6.8), color=INK, width_pt=0.4)
    add_text(s, MX, Inches(4.7), Inches(6.8), Inches(1.5),
             "Non è un problema di volontà — è il design delle piattaforme che ottimizza l'engagement sui primi secondi. Una volta interrotti, servono in media 25 minuti per recuperare la concentrazione precedente.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
    # Side
    rx = Inches(8.2); ry = Inches(2.0)
    add_text(s, rx, ry, Inches(4.5), Inches(0.7),
             "Tempo medio di attenzione, su un singolo schermo.",
             font=FONT_DISPLAY_IT, size=15, color=INK_2, italic=True, line_spacing=1.25)
    rows = [("2004", "150 secondi"), ("2012", "75 secondi"),
            ("2016 — 24", "47 secondi"),
            ("Recovery", "25 min per tornare alla concentrazione")]
    ry = Inches(2.8)
    row_h = Inches(0.42)
    for yr, val in rows:
        add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
        add_text(s, rx, ry + Inches(0.08), Inches(1.1), Inches(0.3),
                 yr, font=FONT_MONO, size=9, color=INK_MUTE, letter_spacing=2)
        add_text(s, rx + Inches(1.2), ry + Inches(0.07), Inches(3.3), Inches(0.3),
                 val, font=FONT_BODY, size=10.5, color=INK)
        ry += row_h
    add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
    source_line(s, rx, ry + Inches(0.1), Inches(4.5), "Gloria Mark · UC Irvine 2023")
    # For team box
    box_y = Inches(5.5)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(1.4), fill=PAPER_3, line=None)
    add_text(s, MX + Inches(0.3), box_y + Inches(0.2), Inches(2.6), Inches(0.5),
             "Cosa significa\nper il team Marangoni",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2, line_spacing=1.3)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.2), Inches(9.4), Inches(1.1),
             "Il vostro video di open day da 8 minuti viene guardato in media 47 secondi. "
             "Non è un fallimento del montaggio — è il dato strutturale del salotto in cui state parlando. "
             "Tutto va progettato per funzionare anche se chi guarda si ferma a 30 secondi: "
             "gancio nei primi 8s, messaggio chiave entro 30s, CTA visibile sempre. "
             "Ogni minuto extra è un bonus, non un'aspettativa.",
             font=FONT_BODY, size=10.5, color=INK_2, line_spacing=1.4)


def slide_05_tempo_social(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 01 · Tempo digitale",
               "Parte 1 · Evoluzione dei media", "N° 005 / 028")
    add_text(s, MX, Inches(0.95), SW - 2*MX, Inches(0.5),
             "Mentre noi passiamo circa 2h e 21m al giorno sui social, loro — la Gen Alpha che entrerà fra 12-36 mesi nei nostri corsi — ne passano quasi il doppio davanti a uno schermo.",
             font=FONT_BODY, size=14, color=INK, line_spacing=1.4)
    # Big number
    eyebrow(s, MX, Inches(2.0), Inches(7), "Tempo medio social · global vs Gen Alpha")
    add_rich(s, MX, Inches(2.35), Inches(8), Inches(2.5), [
        {"text": "2", "font": FONT_DISPLAY, "size": 140, "color": INK},
        {"text": "h ", "font": FONT_DISPLAY, "size": 56, "color": INK_MUTE},
        {"text": "21", "font": FONT_DISPLAY, "size": 140, "color": INK},
        {"text": "m", "font": FONT_DISPLAY, "size": 56, "color": INK_MUTE},
    ], line_spacing=0.9)
    add_hline(s, MX, Inches(4.5), Inches(6.8), color=INK, width_pt=0.3)
    add_text(s, MX, Inches(4.6), Inches(6.8), Inches(1.4),
             "Il dato globale 2025. Per il vostro prospect 8-12 anni siamo a 4h 44m al giorno davanti a uno schermo; per i 13-18 a 7h 22m. Non state competendo per ritagliare nuova attenzione: state competendo per stare dentro l'attenzione che è già lì.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
    # Side
    rx = Inches(8.2); ry = Inches(2.0)
    add_text(s, rx, ry, Inches(4.5), Inches(0.7),
             "Cinque miliardi di identità, sette piattaforme a testa.",
             font=FONT_DISPLAY_IT, size=14, color=INK_2, italic=True, line_spacing=1.25)
    rows = [("5,24 mld", "identità social attive (+4,1% YoY)"),
            ("6,7", "piattaforme usate al mese"),
            ("4h 44m", "Gen Alpha 8-12"),
            ("7h 22m", "Gen Alpha 13-18")]
    ry = Inches(2.8); row_h = Inches(0.45)
    for yr, val in rows:
        add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
        add_text(s, rx, ry + Inches(0.08), Inches(1.3), Inches(0.3),
                 yr, font=FONT_MONO, size=9, color=INK_MUTE, letter_spacing=2)
        add_text(s, rx + Inches(1.4), ry + Inches(0.07), Inches(3.1), Inches(0.3),
                 val, font=FONT_BODY, size=10.5, color=INK)
        ry += row_h
    add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
    source_line(s, rx, ry + Inches(0.1), Inches(4.5),
                "We Are Social · GWI Q4 2024 · DKC Gen Alpha 2025")
    # Bottom narrative
    add_text(s, MX, Inches(5.7), SW - 2*MX, Inches(1.3),
             "7 ore al giorno × 7 giorni = 49 ore alla settimana. È più di un lavoro full-time, è più tempo di quanto un genitore passi col proprio figlio adolescente. Tutto quello che c'è da capire del prospect — gusti, linguaggio, valori, dubbi — vive dentro quelle 49 ore. Non in un sondaggio, non in un open day.",
             font=FONT_BODY, size=12, color=INK, line_spacing=1.45, italic=False)


def slide_06_gen_alpha(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 01 · Gen Alpha — il profilo chiave",
               "Parte 1 · Evoluzione dei media", "N° 006 / 028")
    # Left col
    eyebrow(s, MX, Inches(0.95), Inches(6),
            "Il primo target Marangoni interamente digital-native")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Gen ", "r"), ("Alpha", "i"), ("\nè già nella\nvostra pipeline.", "r")],
                base_size=44, line_spacing=0.95)
    add_text(s, MX, Inches(3.6), Inches(6.5), Inches(2),
             "Una ragazza di 16 anni in questo momento sta scegliendo, fra 1.000 video YouTube e 200 prompt ChatGPT, dove iscriversi a 19. È nata l'anno in cui Instagram è arrivato sull'iPhone. Non ricorda un mondo senza scroll infinito. Per lei una brochure cartacea è folklore.",
             font=FONT_BODY, size=12, color=INK_2, line_spacing=1.4)
    # Right data list
    items = [
        ("68%", "Gen Alpha 7-14 US usa YouTube regolarmente — piattaforma #1 (PwC 2026)"),
        ("21 → 46%", "TikTok: 21% a 7-9 anni → 46% a 13-14. Si attiva con l'adolescenza."),
        ("66%", "Genitori 10-15 anni: figli influenzano acquisti clothing — categoria TOP."),
        ("$250B", "Spesa USA totale influenzata dalla Gen Alpha nel 2026 (Teneo)"),
    ]
    rx = Inches(7.4); ry = Inches(1.0)
    row_h = Inches(1.0)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.4)
        add_text(s, rx, ry + Inches(0.15), Inches(1.8), Inches(0.7), big,
                 font=FONT_DISPLAY, size=28, color=INK, line_spacing=1)
        add_text(s, rx + Inches(2), ry + Inches(0.18), Inches(3.3), Inches(0.8),
                 lab, font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
        ry += row_h
    add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.4)
    # For team
    box_y = Inches(5.5)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(1.2), fill=PAPER_3)
    add_text(s, MX + Inches(0.3), box_y + Inches(0.2), Inches(2.6), Inches(0.5),
             "Take-away\nper il team",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2, line_spacing=1.3)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.2), Inches(9.4), Inches(0.9),
             "I prospect Foundation 2027-2030 sono Alpha oggi. Non leggono brochure, guardano video. Sono creator prima che spettatori. Quando l'Alpha decide, il genitore Millennial fa la ricerca di follow-up: parlate a entrambi, su canali diversi, con tono coerente.",
             font=FONT_BODY, size=10.5, color=INK_2, line_spacing=1.4)
    source_line(s, MX, Inches(6.8), SW - 2*MX,
                "PwC Gen Alpha Survey gen-feb 2026 (n=1.004 US, 7-14 anni) · Teneo 2025-2026 · EMARKETER 2026")


def slide_07_news(prs):
    s = add_slide(prs, 0, PAPER_3)
    add_chrome(s, "PoliMi × Marangoni", "§ 01 · Il flusso delle news",
               "Parte 1 · Evoluzione dei media", "N° 007 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(5), "News, USA 2025")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Per la prima volta\ni social ", "r"), ("superano", "i"),
                 ("\nla TV.", "r")], base_size=44, line_spacing=0.95)
    add_text(s, MX, Inches(3.7), Inches(6.5), Inches(0.9),
             "Il 56% dei Gen Alpha 11-14 cerca prodotti prima su YouTube, poi TikTok (22%), Instagram (12%).",
             font=FONT_DISPLAY_IT, size=14, color=INK_2, italic=True, line_spacing=1.3)
    source_line(s, MX, Inches(4.5), Inches(6.5),
                "Reuters Institute Digital News Report 2025 · Amra & Elma 2025")
    # For team box
    box_y = Inches(5.0)
    add_rect(s, MX, box_y, Inches(6.5), Inches(1.6), fill=PAPER)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.2), Inches(2), Inches(0.5),
             "Cosa significa\nper il team",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2, line_spacing=1.3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.8), Inches(6), Inches(0.8),
             "Se annunciate un nuovo corso solo via newsletter, sito e PR, per metà del vostro target prospect quel corso non esiste. La notizia 'esiste' se è in un video.",
             font=FONT_BODY, size=10.5, color=INK_2, line_spacing=1.4)
    # Right: trust bars
    rx = Inches(7.3); ry = Inches(1.0)
    bars = [("Social media", 54, True), ("TV", 50, False), ("Siti news", 48, False),
            ("Video format on social", 65, True),
            ("Gen Alpha 11-14 → YouTube", 56, True),
            ("Non distingue vero/falso", 58, False)]
    bar_w = Inches(4.0); row_h = Inches(0.7)
    for lab, pct, accent in bars:
        add_text(s, rx, ry, Inches(1.7), Inches(0.3), lab,
                 font=FONT_BODY, size=10, color=INK, line_spacing=1.2)
        bg_w = bar_w
        bar_x = rx + Inches(1.8)
        # Background
        add_rect(s, bar_x, ry + Inches(0.07), bg_w, Inches(0.18),
                 fill=RGBColor(0xE0, 0xDB, 0xD0))
        # Fill
        add_rect(s, bar_x, ry + Inches(0.07), Inches(bar_w.inches * pct / 100), Inches(0.18),
                 fill=ROSSO if accent else INK)
        add_text(s, bar_x + bg_w + Inches(0.1), ry, Inches(0.6), Inches(0.3),
                 f"{pct}%", font=FONT_DISPLAY, size=14, color=INK)
        ry += row_h


def slide_08_volume(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 01 · Volume del contenuto",
               "Parte 1 · Evoluzione dei media", "N° 008 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Quanto contenuto produciamo, ogni giorno")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("La scarsità non è il contenuto —\nè l'", "r"),
                 ("attenzione", "i"), (".", "r")], base_size=38, line_spacing=1.0)
    add_text(s, MX, Inches(2.8), SW - 2*MX, Inches(0.7),
             "Ogni giorno, mentre noi prepariamo un post Instagram, su YouTube vengono caricati 20 milioni di video e su TikTok 34. Provate a immaginare di 'competere' con quel volume: non si può. Bisogna cambiare gioco.",
             font=FONT_BODY, size=12, color=INK, line_spacing=1.4)
    # Platform table
    plats = [("YouTube", "20M", "Video al giorno", "200B+", "View Shorts / giorno"),
             ("TikTok", "~34M", "Video al giorno", "152 min", "Tempo medio under-26 / giorno"),
             ("Instagram", "~95M", "Foto + video / giorno", "2 mld", "Utenti totali")]
    cell_w = Inches(4.1); gap = Inches(0.1)
    cy = Inches(3.8); ch = Inches(1.5)
    for i, (name, v1, l1, v2, l2) in enumerate(plats):
        cx = MX + i * (cell_w + gap)
        add_rect(s, cx, cy, cell_w, ch, fill=PAPER_3)
        add_text(s, cx + Inches(0.25), cy + Inches(0.15), cell_w, Inches(0.35),
                 name, font=FONT_DISPLAY, size=18, color=INK)
        add_text(s, cx + Inches(0.25), cy + Inches(0.55), Inches(1.2), Inches(0.3),
                 v1, font=FONT_DISPLAY, size=18, color=ROSSO)
        add_text(s, cx + Inches(1.5), cy + Inches(0.6), Inches(2.5), Inches(0.3),
                 l1, font=FONT_BODY, size=9, color=INK_2)
        add_text(s, cx + Inches(0.25), cy + Inches(0.95), Inches(1.2), Inches(0.3),
                 v2, font=FONT_DISPLAY, size=18, color=ROSSO)
        add_text(s, cx + Inches(1.5), cy + Inches(1.0), Inches(2.5), Inches(0.3),
                 l2, font=FONT_BODY, size=9, color=INK_2)
    add_text(s, MX, Inches(5.5), SW - 2*MX, Inches(0.7),
             "Una libreria infinita, e 47 secondi di attenzione: la domanda non è 'come pubblichiamo di più', è 'come ci facciamo trovare quando qualcuno apre la mappa'. È il salto mentale che porteremo nel Modulo 4 con SEO e GEO.",
             font=FONT_BODY, size=11, color=INK_2, line_spacing=1.4, italic=False)
    # For team
    box_y = Inches(6.3)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.55), fill=PAPER_3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.08), Inches(2.4), Inches(0.4),
             "Cosa significa per il team Marangoni",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.1), Inches(9.4), Inches(0.4),
             "Non dovete competere col volume — non vincerete mai sulla quantità. Dovete vincere sulla trovabilità: essere il risultato giusto al momento giusto.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.3)


def slide_div_p2(prs):
    section_divider(prs, "02", "Parte 2",
                    [("Tre tipi di\npiattaforma e il\ndominio ", "r"),
                     ("YouTube", "i"), (".", "r")],
                    "Networking, Discovery, Entertainment. E una piattaforma che le riassume tutte per la Gen Alpha.",
                    "§ 02 / 05", "Parte 2 di 5")


def slide_09_tre_logiche(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · Tre logiche, tre piattaforme",
               "Parte 2 · Tre piattaforme", "N° 009 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(9), "Non tutte le piattaforme servono alla stessa cosa")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Networking · Discovery · ", "r"), ("Entertainment", "i"), (".", "r")],
                base_size=38, line_spacing=1.0)
    # Three columns
    cols = [
        ("01 · Networking", "Graph\nlogic",
         ["Logica chi conosci", "Identità + relazioni", "Facebook · LinkedIn · WhatsApp"],
         "Per Marangoni: recruiting docenti, partner industry, comunicazione 1:1 famiglie.",
         False),
        ("02 · Discovery", "Search\n+ intent",
         ["Logica ispirazione + ricerca", "Mood, portfolio, prodotto",
          "Pinterest · RedNote · Google"],
         "Per Marangoni: portfolio inspiration, ricerca corsi, bacino prospect Cina.",
         False),
        ("03 · Entertainment", "For You\nlogic",
         ["Algoritmo watch-time + interesse",
          "Intrattenimento + apprendimento passivo", "YouTube · TikTok · Reels"],
         "Per Marangoni: dove vive il vostro prospect Gen Alpha. Priorità #1.",
         True),
    ]
    cx = MX; cy = Inches(3.0)
    col_w = Inches(4.07); col_h = Inches(3.7); gap = Inches(0.12)
    for i, (head, h3, bullets, foot, accent) in enumerate(cols):
        x = MX + i * (col_w + gap)
        fill = ROSSO if accent else PAPER_3
        text_c = PAPER if accent else INK
        mute_c = RGBColor(0xFF,0xFF,0xFF) if accent else INK_MUTE
        add_rect(s, x, cy, col_w, col_h, fill=fill)
        add_text(s, x + Inches(0.25), cy + Inches(0.2), col_w, Inches(0.3),
                 head, font=FONT_MONO, size=9, color=mute_c,
                 uppercase=True, letter_spacing=2)
        add_text(s, x + Inches(0.25), cy + Inches(0.55), col_w - Inches(0.5), Inches(1.2),
                 h3, font=FONT_DISPLAY, size=32, color=text_c, line_spacing=0.95)
        # Bullets
        by = cy + Inches(1.75)
        for b in bullets:
            add_text(s, x + Inches(0.25), by, col_w - Inches(0.5), Inches(0.4),
                     "— " + b, font=FONT_BODY, size=10, color=text_c, line_spacing=1.3)
            by += Inches(0.32)
        add_text(s, x + Inches(0.25), cy + col_h - Inches(0.95),
                 col_w - Inches(0.5), Inches(0.9),
                 foot, font=FONT_BODY, size=9.5, color=text_c,
                 italic=False, line_spacing=1.35)


def slide_10_youtube_hero(prs):
    s = add_slide(prs, 0, PAPER_3)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · YouTube — la piattaforma cardine",
               "Parte 2 · Tre piattaforme", "N° 010 / 028")
    # Quote
    add_rich(s, MX, Inches(0.85), SW - 2*MX, Inches(0.6), [
        {"text": "«Per molti bambini di 5 anni oggi, ", "font": FONT_DISPLAY_IT,
         "size": 16, "color": INK_2, "italic": True},
        {"text": "'televisione'", "font": FONT_DISPLAY_IT, "size": 16,
         "color": ROSSO, "italic": True},
        {"text": " è una parola che usano i nonni.»  ", "font": FONT_DISPLAY_IT,
         "size": 16, "color": INK_2, "italic": True},
        {"text": "Precise TV · PARK Research 2025", "font": FONT_MONO, "size": 8,
         "color": INK_MUTE},
    ], line_spacing=1.3)
    eyebrow(s, MX, Inches(1.6), Inches(8), "Perché YouTube viene prima di TikTok, per voi")
    add_rich(s, MX, Inches(1.95), Inches(8), Inches(2.3), [
        {"text": "2,53", "font": FONT_DISPLAY, "size": 130, "color": INK},
        {"text": " mld", "font": FONT_DISPLAY_IT, "size": 44, "color": ROSSO,
         "italic": True},
    ], line_spacing=0.85)
    add_hline(s, MX, Inches(4.05), Inches(6.8), color=INK, width_pt=0.3)
    add_text(s, MX, Inches(4.15), Inches(6.8), Inches(1.4),
             "MAU di YouTube. 70 miliardi di view/giorno solo sugli Shorts. Il dato chiave non è la dimensione assoluta: è la dominanza cross-età sulla Gen Alpha. È sia entertainment che educational, long-form e Shorts. Luogo naturale per una scuola di moda.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
    # Side
    rx = Inches(8.2); ry = Inches(1.7)
    add_text(s, rx, ry, Inches(4.5), Inches(0.6),
             "Dominanza cross-età, cross-device, cross-formato.",
             font=FONT_DISPLAY_IT, size=14, color=INK_2, italic=True)
    rows = [("2-5 anni", "87% preferisce YouTube alla TV"),
            ("6-9 anni", "74% preferisce YouTube"),
            ("10-12 anni", "68% preferisce YouTube"),
            ("Mobile", "64% accede via smartphone"),
            ("Top TV", "13,1% tempo TV totale USA (Nielsen)")]
    ry = Inches(2.4); row_h = Inches(0.4)
    for yr, val in rows:
        add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
        add_text(s, rx, ry + Inches(0.07), Inches(1.2), Inches(0.3),
                 yr, font=FONT_MONO, size=8.5, color=INK_MUTE, letter_spacing=2)
        add_text(s, rx + Inches(1.3), ry + Inches(0.06), Inches(3.2), Inches(0.3),
                 val, font=FONT_BODY, size=10, color=INK)
        ry += row_h
    add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
    source_line(s, rx, ry + Inches(0.1), Inches(4.5),
                "Nielsen · We Are Social 2026 · Precise TV PARK 2025")
    # For team
    box_y = Inches(5.5)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(1.3), fill=PAPER)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.2), Inches(2.4), Inches(0.5),
             "Cosa significa\nper il team Marangoni",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2, line_spacing=1.3)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.15), Inches(9.4), Inches(1.1),
             "YouTube non è 'un altro canale social': è il primo touchpoint della Gen Alpha. Quello che esce oggi cercando 'fashion school Milan', 'BA fashion design Italia', 'studiare moda all'estero' è il vostro biglietto da visita reale — non la brochure, non il sito, non Instagram. Se non vi piace quello che vedete, è lì che si lavora. Modulo 4 entra nel come.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)


def slide_11_networking(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · Networking — dove servono al team",
               "Parte 2 · Tre piattaforme", "N° 011 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(6), "Le reti del lavoro e della vita reale")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Non per la ", "r"), ("Gen Alpha", "i"),
                 (",\nma per chi la ", "r"), ("circonda", "i"), (".", "r")],
                base_size=40, line_spacing=0.95)
    add_text(s, MX, Inches(3.4), Inches(6.5), Inches(2.5),
             "Il 16enne scopre Marangoni su YouTube. Il genitore Millennial verifica Marangoni su Facebook e Google. Lo zio Boomer approva Marangoni vedendo che ha menzioni serie su LinkedIn. Tre persone, tre canali, una sola decisione.\n\nMaria, 17 anni, vede uno Short Marangoni a febbraio. Mamma Stefania, 43, lo cerca su Facebook a marzo per leggere i commenti di altre mamme. Papà Andrea, 47, clicca su LinkedIn ad aprile per vedere chi insegna. Tre touch, tre canali, tre mesi.",
             font=FONT_BODY, size=11, color=INK_2, line_spacing=1.45)
    # Data list
    items = [
        ("1 mld", "LinkedIn: 310M MAU · $17,81B ad rev FY2025. Job-to-be-done: recruiting faculty + partner industry → autorevolezza."),
        ("3,07 mld", "Facebook: bacino genitori Millennial — gruppi 'Liceo X di Milano', 'Open Day fashion school'. Job-to-be-done: trust check."),
        ("2,95 mld", "WhatsApp: canale 1:1 più caldo, già usato dal team admissions. Tasso risposta >90% entro 24h."),
        ("$250B", "Spesa USA totale influenzata dalla Gen Alpha nel 2026 (Teneo)"),
    ]
    rx = Inches(7.4); ry = Inches(1.0); row_h = Inches(1.15)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.4)
        add_text(s, rx, ry + Inches(0.15), Inches(1.9), Inches(0.7), big,
                 font=FONT_DISPLAY, size=26, color=ROSSO if big.startswith("$") else INK,
                 line_spacing=1)
        add_text(s, rx + Inches(2), ry + Inches(0.18), Inches(3.3), Inches(0.95),
                 lab, font=FONT_BODY, size=9.5, color=INK_2, line_spacing=1.35)
        ry += row_h
    add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.4)
    source_line(s, MX, Inches(6.6), SW - 2*MX,
                "Meta Q4 2025 · LinkedIn Official 2025 · Teneo 'Meet Gen Alpha' gen 2026")


def slide_12_discovery(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · Discovery — Pinterest e RedNote",
               "Parte 2 · Tre piattaforme", "N° 012 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(6), "L'estetica e il bacino cinese")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Search visivo,\nlifetime ", "r"), ("lungo", "i"), (".", "r")],
                base_size=44, line_spacing=0.95)
    add_text(s, MX, Inches(3.4), Inches(6.5), Inches(1.3),
             "Pinterest serve a far cristallizzare l'estetica dei vostri corsi nelle moodboard dei prospect. RedNote è il bacino prospect cinese — storicamente 30%+ degli iscritti Marangoni.",
             font=FONT_DISPLAY_IT, size=13, color=INK_2, italic=True, line_spacing=1.35)
    source_line(s, MX, Inches(4.7), Inches(6.5),
                "Pinterest 2025 · BoF/Xiaohongshu 2024-2025 · Sprout Social 2025")
    items = [("570-619M", "Pinterest MAU (+12% YoY); 42% Gen Z. Spesa media utente 2x degli altri social."),
             ("3,88 mesi", "Lifetime medio di un Pin (vs ore o giorni delle altre piattaforme)"),
             ("300M+", "RedNote MAU: 95% sotto 34 anni, 90% donne città cinesi tier 1"),
             ("#1", "App store USA durante ban TikTok gennaio 2025 — 10 giorni consecutivi")]
    rx = Inches(7.4); ry = Inches(1.0); row_h = Inches(1.0)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.4)
        add_text(s, rx, ry + Inches(0.15), Inches(1.9), Inches(0.7), big,
                 font=FONT_DISPLAY, size=26, color=INK, line_spacing=1)
        add_text(s, rx + Inches(2), ry + Inches(0.2), Inches(3.3), Inches(0.8),
                 lab, font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
        ry += row_h
    add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.4)
    # For team
    box_y = Inches(5.5)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(1.1), fill=PAPER_3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.2), Inches(2.4), Inches(0.5),
             "Cosa significa\nper il team",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2, line_spacing=1.3)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.2), Inches(9.4), Inches(0.8),
             "Pinterest = secondo livello, board 'Studio at Marangoni Milano' con foto progetti studenti, spillover su SEO immagini Google. RedNote = cruciale se la sede Shanghai/strategie China-bound sono in agenda.",
             font=FONT_BODY, size=10.5, color=INK_2, line_spacing=1.4)


def slide_13_dove_cerca(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · Dove cerca la Gen Alpha",
               "Parte 2 · Tre piattaforme", "N° 013 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Citazione di apertura · 2022 · ancora attualissima")
    add_rich(s, MX, Inches(1.3), SW - 2*MX, Inches(2.0), [
        {"text": "«Quasi il 40% dei giovani 18-24, quando cerca un posto per pranzare, va su ",
         "font": FONT_DISPLAY_IT, "size": 28, "color": INK, "italic": True},
        {"text": "TikTok o Instagram", "font": FONT_DISPLAY_IT, "size": 28,
         "color": ROSSO, "italic": True},
        {"text": ".»", "font": FONT_DISPLAY_IT, "size": 28, "color": INK, "italic": True},
    ], line_spacing=1.1)
    add_hline(s, MX, Inches(3.4), Inches(5), color=INK, width_pt=0.4)
    source_line(s, MX, Inches(3.5), Inches(7),
                "Prabhakar Raghavan · SVP Google · Fortune Brainstorm Tech 2022")
    add_text(s, MX, Inches(3.9), SW - 2*MX, Inches(0.9),
             "Detto da Google. Tre anni dopo, il dato per la Gen Alpha è ancora più radicale: il 56% degli 11-14 anni cerca un nuovo prodotto prima su YouTube. Se la vostra scuola non è ricercabile su YouTube e TikTok per le keyword chiave, per metà del vostro target prospect non esistete — anche se siete primi su Google.",
             font=FONT_BODY, size=10.5, color=INK_2, line_spacing=1.4)
    # Bottom stats
    items = [("56%", "Gen Alpha 11-14 cerca prodotti prima su YouTube"),
             ("41%", "Gen Z usa social come prima fonte di ricerca"),
             ("46%", "High schooler USA usa AI tools prima di Google")]
    rx = MX; ry = Inches(5.2); row_h = Inches(0.4)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(6.5), color=INK, width_pt=0.3)
        add_text(s, rx, ry + Inches(0.05), Inches(1.2), Inches(0.35),
                 big, font=FONT_DISPLAY, size=20, color=ROSSO)
        add_text(s, rx + Inches(1.4), ry + Inches(0.08), Inches(5), Inches(0.3),
                 lab, font=FONT_BODY, size=10, color=INK_2, line_spacing=1.3)
        ry += row_h
    add_hline(s, rx, ry, Inches(6.5), color=INK, width_pt=0.3)
    # Try box
    bx = Inches(7.4); by = Inches(5.2)
    add_rect(s, bx, by, Inches(5.3), Inches(1.5), fill=INK)
    add_text(s, bx + Inches(0.25), by + Inches(0.15), Inches(2.5), Inches(0.4),
             "[Prova ora in aula]", font=FONT_MONO, size=9, color=GOLD,
             uppercase=True, letter_spacing=2)
    add_text(s, bx + Inches(0.25), by + Inches(0.5), Inches(5), Inches(0.95),
             "Aprite YouTube su mobile davanti a un collega. Cercate 'fashion school Milan', 'BA fashion design Italy', 'studiare moda all'estero'. Marangoni compare? Con quali video? Con quale thumbnail?",
             font=FONT_BODY, size=10, color=PAPER, line_spacing=1.4)


def slide_14_case_edu(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · Come fanno scuola sui video",
               "Parte 2 · Tre piattaforme", "N° 014 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Tre case study education")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Chi ha trasformato\nYouTube in motore\ndi ", "r"),
                 ("iscrizione", "i"), (".", "r")], base_size=42, line_spacing=0.95)
    cards = [("Khan Academy", "Education non-profit",
              "Lezioni gratuite su matematica, scienza, arte. Canale YouTube come gateway al sito. Modello scalabile globalmente.",
              "8,3M", "sub YouTube · 170M+ utenti registrati"),
             ("Crash Course", "Edu serializzato",
              "Co-prodotto con Hank/John Green. Tono editoriale forte, design grafico distintivo, 'lezioni' da 10-13 min in serie tematiche.",
              "16M+", "sub · 2 mld view totali"),
             ("Domestika", "Modello business simile a Marangoni",
              "Corsi creativi a pagamento. YouTube come trailer-engine: pillole gratuite + CTA al corso completo. Validato in fashion, design, illustrazione.",
              "2M+", "sub YouTube · revenue YoY in crescita")]
    cx_start = MX; cy = Inches(3.7); col_w = Inches(4.1); ch = Inches(2.6); gap = Inches(0.1)
    for i, (name, tag, action, val, sub) in enumerate(cards):
        x = cx_start + i * (col_w + gap)
        add_rect(s, x, cy, col_w, ch, fill=PAPER_3)
        add_text(s, x + Inches(0.25), cy + Inches(0.15), col_w - Inches(0.5), Inches(0.45),
                 name, font=FONT_DISPLAY, size=18, color=INK, line_spacing=1)
        add_text(s, x + Inches(0.25), cy + Inches(0.55), col_w, Inches(0.25),
                 tag, font=FONT_MONO, size=8, color=ROSSO, uppercase=True, letter_spacing=2)
        add_text(s, x + Inches(0.25), cy + Inches(0.85), col_w - Inches(0.5), Inches(1.2),
                 action, font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
        add_text(s, x + Inches(0.25), cy + ch - Inches(0.55), Inches(1.5), Inches(0.4),
                 val, font=FONT_DISPLAY, size=24, color=ROSSO)
        add_text(s, x + Inches(1.7), cy + ch - Inches(0.4), col_w - Inches(2), Inches(0.4),
                 sub, font=FONT_MONO, size=7.5, color=INK_MUTE, line_spacing=1.3, uppercase=True, letter_spacing=2)
    # Pattern box
    box_y = Inches(6.45)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.55), fill=INK)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.1), Inches(3), Inches(0.4),
             "Pattern comune (applicabile a voi)",
             font=FONT_MONO, size=8.5, color=GOLD, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(3.5), box_y + Inches(0.1), Inches(9.4), Inches(0.4),
             "Format ricorrenti, cadenza prevedibile, callback espliciti dal video gratuito al prodotto a pagamento.",
             font=FONT_BODY, size=10, color=PAPER, line_spacing=1.3)


def slide_15_youtube_fashion(prs):
    s = add_slide(prs, 0, PAPER_3)
    add_chrome(s, "PoliMi × Marangoni", "§ 02 · Come abita YouTube il fashion",
               "Parte 2 · Tre piattaforme", "N° 015 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Tre modi diversi di stare su YouTube")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Teatro · Documentario · ", "r"), ("Masterclass", "i"), (".", "r")],
                base_size=38, line_spacing=1.0)
    cards = [("Jacquemus", "Entertainment · teatro",
              "Identità visiva forte; campagna AI 'Le Bambino Paris CGI' >2M view su TikTok, riusata su YouTube. Anche un brand fashion può essere 'teatrale' se ha un'estetica riconoscibile.",
              "Per voi:", "i lanci dei collettivi studenti"),
             ("Parsons", "Education · documentario",
              "Canale ufficiale con commencement speeches, faculty lectures, virtual tour. Format documentaristico, durata 5-15 min, cadenza mensile.",
              "Per voi:", "campus tour multi-sede"),
             ("BoF Education", "Industry + edu · masterclass",
              "Format short-form formativi su mestieri della moda, masterclass con executive. YouTube come anteprima del prodotto BoF Education a pagamento.",
              "Per voi:", "short formativi sui mestieri")]
    cx_start = MX; cy = Inches(2.8); col_w = Inches(4.1); ch = Inches(3.7); gap = Inches(0.1)
    for i, (name, tag, action, v, sub) in enumerate(cards):
        x = cx_start + i * (col_w + gap)
        add_rect(s, x, cy, col_w, ch, fill=PAPER)
        add_text(s, x + Inches(0.25), cy + Inches(0.2), col_w - Inches(0.5), Inches(0.5),
                 name, font=FONT_DISPLAY, size=22, color=INK, line_spacing=1)
        add_text(s, x + Inches(0.25), cy + Inches(0.7), col_w, Inches(0.3),
                 tag, font=FONT_MONO, size=8, color=ROSSO, uppercase=True, letter_spacing=2)
        add_text(s, x + Inches(0.25), cy + Inches(1.1), col_w - Inches(0.5), Inches(2),
                 action, font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
        add_text(s, x + Inches(0.25), cy + ch - Inches(0.85), col_w, Inches(0.4),
                 v, font=FONT_DISPLAY, size=20, color=ROSSO)
        add_text(s, x + Inches(0.25), cy + ch - Inches(0.5), col_w - Inches(0.5), Inches(0.5),
                 sub, font=FONT_BODY_IT, size=10.5, color=INK_2, italic=True, line_spacing=1.3)


def slide_div_p3(prs):
    section_divider(prs, "03", "Parte 3",
                    [("Platform economy\ne creator economy\ndella ", "r"),
                     ("formazione", "i"), (".", "r")],
                    "Chi paga la festa, chi guadagna, e perché serve pensare come inserzionista anche quando si vendono corsi.",
                    "§ 03 / 05", "Parte 3 di 5")


def slide_16_soldi(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 03 · Il bilancio della platform economy",
               "Parte 3 · Platform economy", "N° 016 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Ad revenue 2024-2025")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Chi paga la festa?\nGli inserzionisti. ", "r"),
                 ("Voi compresi", "i"), (".", "r")], base_size=38, line_spacing=1.0)
    # 5 platform cells
    plats = [("Meta", "$165B", "Ad revenue 2024", False),
             ("YouTube", "$36,15B", "+14,6% YoY", True),
             ("TikTok", "$23,6B", "2025 · proj. $33-34B 2026", False),
             ("LinkedIn", "$17,81B", "FY2025", False),
             ("Pinterest", "$4,22B", "+14% YoY", False)]
    cx_start = MX; cy = Inches(3.3); col_w = Inches(2.45); ch = Inches(1.7); gap = Inches(0.08)
    for i, (name, val, lab, accent) in enumerate(plats):
        x = cx_start + i * (col_w + gap)
        fill = ROSSO if accent else PAPER_3
        text_c = PAPER if accent else INK
        mute_c = RGBColor(0xFF,0xFF,0xFF) if accent else INK_MUTE
        add_rect(s, x, cy, col_w, ch, fill=fill)
        add_text(s, x + Inches(0.2), cy + Inches(0.15), col_w, Inches(0.4),
                 name, font=FONT_DISPLAY, size=16, color=text_c)
        add_text(s, x + Inches(0.2), cy + Inches(0.55), col_w, Inches(0.55),
                 val, font=FONT_DISPLAY, size=24, color=text_c)
        add_text(s, x + Inches(0.2), cy + Inches(1.15), col_w, Inches(0.4),
                 lab, font=FONT_BODY, size=9, color=mute_c, line_spacing=1.3)
    # For team
    box_y = Inches(5.3)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(1.1), fill=PAPER_3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.2), Inches(2.4), Inches(0.5),
             "Cosa significa\nper il team",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True,
             letter_spacing=2, line_spacing=1.3)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.2), Inches(9.4), Inches(0.8),
             "Ogni volta che pubblicate organico, state competendo con un inserzionista che paga per la stessa attenzione. Significa: thumbnail come ad creative, hook come headline, CTA come landing page.",
             font=FONT_BODY, size=10.5, color=INK_2, line_spacing=1.4)
    source_line(s, MX, Inches(6.55), SW - 2*MX,
                "Alphabet 10-K 2025 · eMarketer 2025-2026 · Meta 2024")


def slide_17_creator(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 03 · Creator economy",
               "Parte 3 · Platform economy", "N° 017 / 028")
    add_rich(s, MX, Inches(0.85), SW - 2*MX, Inches(0.6), [
        {"text": "«Il vostro prossimo grande open day potrebbe essere un Reel da 40 secondi girato dalla cucina di una vostra alumna.»",
         "font": FONT_DISPLAY_IT, "size": 16, "color": INK_2, "italic": True},
    ], line_spacing=1.3)
    eyebrow(s, MX, Inches(1.6), Inches(8), "Creator economy 2026 → 2027")
    add_rich(s, MX, Inches(1.95), Inches(8), Inches(2.3), [
        {"text": "$214", "font": FONT_DISPLAY, "size": 130, "color": INK},
        {"text": " mld", "font": FONT_DISPLAY_IT, "size": 40, "color": ROSSO,
         "italic": True},
    ], line_spacing=0.9)
    add_hline(s, MX, Inches(4.05), Inches(6.8), color=INK, width_pt=0.3)
    add_text(s, MX, Inches(4.15), Inches(6.8), Inches(1.5),
             "Mercato globale 2026 in rotta verso $480 mld nel 2027 (Goldman Sachs). I creator non sono più un canale — sono il canale. Brand spendono oltre $11,6 mld in partnership dirette (+21% YoY). Marangoni può comprare audience qualificata per molto meno di una campagna paid tradizionale.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
    rx = Inches(8.2); ry = Inches(1.7)
    add_text(s, rx, ry, Inches(4.5), Inches(0.6),
             "Tre partnership-type per Marangoni.",
             font=FONT_DISPLAY_IT, size=14, color=INK_2, italic=True)
    rows = [("$43,9B", "US creator ad spend 2026 (+18% YoY)"),
            ("$11,6B", "Brand deal diretti (+21% YoY)"),
            ("86%", "Creator usa GenAI nel workflow"),
            ("$133,7B", "Digital education market entro 2030 (CAGR 31%)")]
    ry = Inches(2.4); row_h = Inches(0.42)
    for yr, val in rows:
        add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
        add_text(s, rx, ry + Inches(0.07), Inches(1.3), Inches(0.3),
                 yr, font=FONT_MONO, size=8.5, color=INK_MUTE, letter_spacing=2)
        add_text(s, rx + Inches(1.4), ry + Inches(0.06), Inches(3.1), Inches(0.3),
                 val, font=FONT_BODY, size=10, color=INK)
        ry += row_h
    add_hline(s, rx, ry, Inches(4.5), color=INK, width_pt=0.3)
    source_line(s, rx, ry + Inches(0.1), Inches(4.5),
                "Research Nester · IAB · CreatorIQ · Goldman Sachs · Pulse 2026")
    add_text(s, MX, Inches(5.7), SW - 2*MX, Inches(1.4),
             "Un confronto secco: una campagna Meta paid per 1.000 prospect qualificati costa €4.000-8.000. Un'alumna con 8.000 follower autentici che pubblica un Reel onesto su 'perché ho scelto Marangoni' arriva a un'audience della stessa qualità per quanto costa la sua borsa di studio.",
             font=FONT_BODY, size=11.5, color=INK, line_spacing=1.45)


def slide_18_edu_creator(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 03 · Education creator economy",
               "Parte 3 · Platform economy", "N° 018 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(6), "Il sotto-mercato che vi interessa")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Chi guadagna\nfacendo ", "r"), ("formazione", "i"),
                 ("\nsu YouTube.", "r")], base_size=38, line_spacing=0.95)
    add_text(s, MX, Inches(3.4), Inches(6.5), Inches(1.3),
             "Education è la categoria #3 di YouTube per watch time globale, dopo entertainment e music. CPM Education $10-20 vs Beauty/Fashion $4-15: la formazione paga il triplo. E il 45% dei Gen Alpha guarda tutorial online per imparare.",
             font=FONT_DISPLAY_IT, size=12, color=INK_2, italic=True, line_spacing=1.35)
    box_y = Inches(4.9)
    add_rect(s, MX, box_y, Inches(6.5), Inches(1.7), fill=PAPER_3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.15), Inches(4), Inches(0.4),
             "Tre opzioni concrete per Marangoni",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.55), Inches(6), Inches(1.1),
             "1. Partnership con creator fashion-edu già con audience Gen Alpha (Bliss Foster, Justine Leconte).\n2. Alumni come micro-creator con programma ambassador formalizzato (borse/stipend).\n3. Faculty come volti ricorrenti del canale ufficiale (1 serie a tema/docente).",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
    # Right list (6 items)
    items = [("947K", "HauteLeMode (Luke Meagher) — fashion criticism, BoF 500, firma con UTA · 377K IG"),
             ("~310K", "Bliss Foster — analisi storica moda, 'Margiela Series' · alta autorevolezza"),
             ("Justine", "Leconte · designer professionista, contenuti su fit/quality/color theory"),
             ("Zoe Hong", "Fashion design teaching su YouTube (croquis, design process)"),
             ("5,8M", "Ali Abdaal — productivity/study, edu-creator di riferimento globale"),
             ("$10-20", "CPM Education · vs $4-15 Beauty/Fashion. RPM $4-8 (Miraflow 2026)")]
    rx = Inches(7.4); ry = Inches(1.0); row_h = Inches(0.78)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.3)
        add_text(s, rx, ry + Inches(0.12), Inches(1.7), Inches(0.45), big,
                 font=FONT_DISPLAY, size=18, color=INK, line_spacing=1)
        add_text(s, rx + Inches(1.8), ry + Inches(0.15), Inches(3.5), Inches(0.6),
                 lab, font=FONT_BODY, size=9, color=INK_2, line_spacing=1.35)
        ry += row_h
    add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.3)
    source_line(s, MX, Inches(6.7), SW - 2*MX,
                "Hollywood Reporter / Vogue 2025 · VidPros 2026 · Podbrief 2026 · Miraflow 2026")


def slide_19_scuole(prs):
    s = add_slide(prs, 0, PAPER_3)
    add_chrome(s, "PoliMi × Marangoni", "§ 03 · Scuole esplose grazie ai video",
               "Parte 3 · Platform economy", "N° 019 / 028")
    eyebrow(s, MX, Inches(0.85), Inches(10),
            "Quando il canale video sposta i numeri di iscrizione · ciclo 2025")
    title_block(s, MX, Inches(1.2), Inches(12),
                [("Quattro storie, una stessa ", "r"), ("lezione", "i"), (".", "r")],
                base_size=34, line_spacing=1.0)
    add_text(s, MX, Inches(2.3), SW - 2*MX, Inches(0.85),
             "Le scuole con picchi di iscrizione 2025 non hanno fatto 'una campagna virale'. Hanno fatto una cosa più noiosa: hanno lasciato che i loro studenti raccontassero la scuola al posto loro, con telefoni e poco budget. Il pattern si ripete.",
             font=FONT_BODY, size=11, color=INK_2, line_spacing=1.4)
    cards = [("Pratt Institute", "Art school NYC · 'Art vs AI'",
              "Storytelling autentico studenti TikTok/YouTube sul tema 'perché scegliere arts in era AI'. Alumni e current students raccontano.",
              "Record surge", "applications Gen Z ciclo 2025 · Common App +5%"),
             ("UCLA", "TikTok UGC · campus culture",
              "Account TikTok alimentato da student-generated content (dorm tour, day-in-the-life). Amplificazione cross-platform via IG Stories.",
              "180K+", "follower TikTok · acceptance rate 9,4% nel 2025"),
             ("Univ. Michigan-Flint", "Digital+social integrato 2025",
              "Campagna integrata con focus transfer/adult learner. Storytelling 'real student outcomes' su YouTube + social.",
              "+9% / +114%", "enrollment fall 2025 · transfer dal 2021"),
             ("Univ. Westminster", "TikTok geo-targeted UK",
              "Hashtag location-based London + serie 'Week in my life', focus su vita urbana e creativa.",
              "~9%", "engagement rate (2× media industry)")]
    cx_start = MX; cy = Inches(3.4); col_w = Inches(3.05); ch = Inches(2.6); gap = Inches(0.07)
    for i, (name, tag, action, val, sub) in enumerate(cards):
        x = cx_start + i * (col_w + gap)
        add_rect(s, x, cy, col_w, ch, fill=PAPER)
        add_text(s, x + Inches(0.2), cy + Inches(0.15), col_w - Inches(0.4), Inches(0.55),
                 name, font=FONT_DISPLAY, size=14, color=INK, line_spacing=1)
        add_text(s, x + Inches(0.2), cy + Inches(0.65), col_w, Inches(0.3),
                 tag, font=FONT_MONO, size=7, color=ROSSO, uppercase=True, letter_spacing=2)
        add_text(s, x + Inches(0.2), cy + Inches(1.0), col_w - Inches(0.4), Inches(1.0),
                 action, font=FONT_BODY, size=8.5, color=INK_2, line_spacing=1.35)
        add_text(s, x + Inches(0.2), cy + ch - Inches(0.7), col_w, Inches(0.35),
                 val, font=FONT_DISPLAY, size=16, color=ROSSO)
        add_text(s, x + Inches(0.2), cy + ch - Inches(0.4), col_w - Inches(0.4), Inches(0.5),
                 sub, font=FONT_MONO, size=7, color=INK_MUTE, line_spacing=1.3,
                 uppercase=True, letter_spacing=2)
    # Bottom narrative + box
    add_text(s, MX, Inches(6.1), SW - 2*MX, Inches(0.4),
             "Il caso più rappresentativo è Pratt: studenti raccontano con voce tremante e iPhone perché hanno scelto un mestiere creativo in epoca AI. Risultato: record di applications Gen Z.",
             font=FONT_BODY, size=9, color=INK_2, line_spacing=1.35)
    box_y = Inches(6.45)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.5), fill=INK)
    add_text(s, MX + Inches(0.2), box_y + Inches(0.1), Inches(4), Inches(0.3),
             "Per il team Marangoni:",
             font=FONT_MONO, size=8, color=GOLD, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(3.5), box_y + Inches(0.1), Inches(9.4), Inches(0.3),
             "Non è il 'video virale' che converte: è la sequenza coerente di contenuti studente-led che porta dal scopro al compilo.",
             font=FONT_BODY, size=9, color=PAPER, line_spacing=1.3)


def slide_div_p4(prs):
    section_divider(prs, "04", "Parte 4",
                    [("Nuovi comportamenti\ndei consumatori\ne del ", "r"),
                     ("prospect", "i"), (".", "r")],
                    "Funnel rotto, fiducia migrata ai creator, autenticità che batte la patinatura.",
                    "§ 04 / 05", "Parte 4 di 5")


def slide_20_funnel(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 04 · Il funnel non esiste più",
               "Parte 4 · Comportamenti", "N° 020 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Dal funnel al messy middle")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("8-12 touchpoint\nprima di una ", "r"),
                 ("application", "i"), (".", "r")], base_size=38, line_spacing=1.0)
    # Left: old funnel
    fx = MX; fy = Inches(3.3); fw = Inches(5.8); fh = Inches(2.5)
    stages = [("Awareness", 0), ("Consideration", 0.25),
              ("Decision", 0.5), ("Application", 0.75)]
    stage_h = Inches(0.5)
    for i, (lab, inset) in enumerate(stages):
        sx = fx + Inches(inset)
        sw = fw - Inches(inset * 2)
        sy = fy + i * (stage_h + Inches(0.05))
        add_rect(s, sx, sy, sw, stage_h, fill=INK)
        add_text(s, sx, sy + Inches(0.12), sw, Inches(0.3), lab,
                 font=FONT_BODY, size=11, color=PAPER, align="center")
    add_text(s, fx, fy + Inches(2.4), fw, Inches(0.3),
             "Funnel tradizionale (obsoleto)",
             font=FONT_MONO, size=8, color=INK_MUTE, align="center",
             uppercase=True, letter_spacing=2)
    # Right: messy nodes
    rx = Inches(7.2); ry = Inches(3.0); rw = Inches(5.7); rh = Inches(2.8)
    add_rect(s, rx, ry, rw, rh, fill=PAPER, line=INK, line_w=0.3)
    nodes = [("YouTube", 0.1, 0.15, False), ("ChatGPT", 0.7, 0.2, True),
             ("Sito", 0.3, 0.42, False), ("IG", 0.55, 0.3, False),
             ("Reddit", 0.12, 0.65, False), ("WhatsApp", 0.7, 0.7, True),
             ("Alumni", 0.85, 0.5, False), ("Open Day", 0.5, 0.55, False)]
    for lab, fx_pct, fy_pct, accent in nodes:
        nx = rx + Inches(rw.inches * fx_pct)
        ny = ry + Inches(rh.inches * fy_pct)
        nw = Inches(1.1); nh = Inches(0.32)
        add_rect(s, nx, ny, nw, nh,
                 fill=ROSSO if accent else INK,
                 line=ROSSO if accent else INK, line_w=0.3)
        add_text(s, nx, ny + Inches(0.05), nw, Inches(0.25), lab,
                 font=FONT_BODY, size=9, color=PAPER, align="center")
    add_text(s, rx, ry + rh + Inches(0.05), rw, Inches(0.3),
             "Modello loop · McKinsey/Google",
             font=FONT_MONO, size=8, color=INK_MUTE, align="center",
             uppercase=True, letter_spacing=2)
    # For team
    box_y = Inches(6.3)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.55), fill=PAPER_3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.1), Inches(2.4), Inches(0.4),
             "Cosa significa per il team",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.1), Inches(9.4), Inches(0.4),
             "Smettete di pensare in stadi sequenziali. Stesso messaggio su YouTube, sito, ChatGPT, WhatsApp, evento. 40% giudica le risposte AI più affidabili della pubblicità.",
             font=FONT_BODY, size=9.5, color=INK_2, line_spacing=1.3)


def slide_21_fiducia(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 04 · Fiducia · brand vs creator vs peers",
               "Parte 4 · Comportamenti", "N° 021 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(6), "Di chi si fidano davvero")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Studenti e alumni sono\nil vostro ufficio ", "r"),
                 ("fiducia", "i"), (".", "r")], base_size=36, line_spacing=0.95)
    add_text(s, MX, Inches(3.3), Inches(6.5), Inches(1.7),
             "Per la Gen Alpha, il proprio creator preferito è affidabile quanto un genitore: lasciate che il numero affondi — quanto la propria famiglia. È lo stesso meccanismo per cui un consiglio di un'amica vale più di una pubblicità in TV. Solo che oggi l''amica' è una sconosciuta su YouTube con la luce naturale e una webcam.",
             font=FONT_BODY, size=11, color=INK_2, line_spacing=1.4)
    box_y = Inches(5.2)
    add_rect(s, MX, box_y, Inches(6.5), Inches(1.4), fill=PAPER_3)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.15), Inches(4), Inches(0.4),
             "Per il team Marangoni:",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.55), Inches(6), Inches(0.85),
             "Programma 'ambassador studenti' con compensation reale (stipend o sconto retta), brief light, libertà editoriale. Una studentessa con 8.000 follower autentici vale più di una campagna ad da €15K.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
    # Right data list
    items = [("~50%", "Gen Alpha si fida dei propri influencer preferiti tanto quanto della famiglia"),
             ("56%", "Gen Alpha advertising influence — YouTube (TikTok 22%, IG/Snap 12%)"),
             ("60%", "Gen Z/Alpha si fida di un creator più del brand (Edelman 2025)"),
             ("70%", "Adolescenti cita 'la mia esperienza' come riferimento principale"),
             ("94%", "Organizzazioni: influencer marketing supera ad digitale · ROI 2-3×"),
             ("2-3×", "Education accounts su TikTok: engagement 2× media industry")]
    rx = Inches(7.4); ry = Inches(1.0); row_h = Inches(0.8)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.3)
        accent = big in ("56%", "~50%")
        add_text(s, rx, ry + Inches(0.12), Inches(1.4), Inches(0.45),
                 big, font=FONT_DISPLAY, size=20, color=ROSSO if accent else INK)
        add_text(s, rx + Inches(1.5), ry + Inches(0.15), Inches(3.8), Inches(0.65),
                 lab, font=FONT_BODY, size=9, color=INK_2, line_spacing=1.35)
        ry += row_h
    add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.3)
    source_line(s, MX, Inches(6.7), SW - 2*MX,
                "Edelman Trust Barometer 2025 · AECF 2025-26 · Greenbook 2025-26 · Sprout Social 2026")


def slide_22_authenticity(prs):
    s = add_slide(prs, 0, PAPER_3)
    add_chrome(s, "PoliMi × Marangoni", "§ 04 · Authenticity-first",
               "Parte 4 · Comportamenti", "N° 022 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8),
            "Cosa apprezza la Gen Alpha in chi gli vende formazione")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Trasparenza prima\ndi tutto — e di ", "r"),
                 ("tutti", "i"), (".", "r")], base_size=42, line_spacing=0.95)
    # Two columns
    lx = MX; rx = Inches(7.0); cy = Inches(3.5)
    add_text(s, lx, cy, Inches(5.5), Inches(0.3), "COSA CERCA",
             font=FONT_MONO, size=10, color=INK, uppercase=True, letter_spacing=2, bold=True)
    add_hline(s, lx, cy + Inches(0.35), Inches(5.5), color=INK, width_pt=1)
    add_text(s, rx, cy, Inches(5.5), Inches(0.3), "ANTI-PATTERN DA EVITARE",
             font=FONT_MONO, size=10, color=ROSSO, uppercase=True, letter_spacing=2, bold=True)
    add_hline(s, rx, cy + Inches(0.35), Inches(5.5), color=ROSSO, width_pt=1)
    pros = [("Trasparenza prezzi:", " più sensibile della Gen Z al costo"),
            ("Vita campus reale:", " mensa, mano camera, no drone con musica epica"),
            ("Peer testimonial:", " studente al 2° anno > docente"),
            ("Cause stance:", " sostenibilità, inclusività, salute mentale"),
            ("Velocità di risposta:", " DM senza risposta in 24h = punti persi")]
    cons = ["Video promo con voice-over patinato e b-roll generico",
            "Risposte standard del chatbot che non rispondono alla vera domanda",
            "Foto IG troppo curate — il campus sembra uno showroom",
            "Avatar AI usato come finto studente in un testimonial",
            "Comunicazione one-way: 'scaricate la brochure'"]
    py = cy + Inches(0.6)
    for label, rest in pros:
        add_text(s, lx, py, Inches(0.3), Inches(0.4), "✓",
                 font=FONT_DISPLAY_IT, size=16, color=ROSSO, italic=True)
        add_rich(s, lx + Inches(0.4), py, Inches(5.1), Inches(0.4), [
            {"text": label, "font": FONT_BODY_BOLD, "size": 11, "color": INK, "bold": True},
            {"text": rest, "font": FONT_BODY, "size": 11, "color": INK_2},
        ], line_spacing=1.35)
        py += Inches(0.55)
    py = cy + Inches(0.6)
    for txt in cons:
        add_text(s, rx, py, Inches(0.3), Inches(0.4), "✗",
                 font=FONT_DISPLAY_IT, size=16, color=INK_MUTE, italic=True)
        add_text(s, rx + Inches(0.4), py, Inches(5.1), Inches(0.4),
                 txt, font=FONT_BODY, size=11, color=INK_2, line_spacing=1.35)
        py += Inches(0.55)
    source_line(s, MX, Inches(6.7), SW - 2*MX,
                "DKC Gen Alpha 2025 · EMARKETER 2026 · Sprout Social Reports 2024-2025")


def slide_23_trend(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 04 · Reference culturale",
               "Parte 4 · Comportamenti", "N° 023 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8), "Tre tendenze contraddittorie")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Quiet luxury · Dupe · ", "r"), ("Resale", "i"), (".", "r")],
                base_size=38, line_spacing=1.0)
    trends = [("01 · Quiet luxury", "Il prestigio 'urlato' perde valore.",
               "Personal luxury globale -2% nel 2024, primo calo in 15 anni. Brunello Cucinelli e Loro Piana doppia cifra.",
               "Bain-Altagamma 2024"),
              ("02 · Dupe culture", "L'estetica si svincola dal prezzo.",
               "#dupe TikTok 6+ mld view; 70% Gen Z ha acquistato dupe nell'ultimo anno.",
               "Morning Consult 2024 · YouGov"),
              ("03 · Resale luxury", "L'usato come scelta, non ripiego.",
               "$32,47 mld nel 2024, proiezione $50,06 mld nel 2030 (CAGR 7,48%).",
               "Arizton 2025")]
    cx_start = MX; cy = Inches(2.9); col_w = Inches(4.1); ch = Inches(2.7); gap = Inches(0.1)
    for i, (num, h3, body, fn) in enumerate(trends):
        x = cx_start + i * (col_w + gap)
        add_rect(s, x, cy, col_w, ch, fill=PAPER)
        add_text(s, x + Inches(0.25), cy + Inches(0.2), col_w, Inches(0.3),
                 num, font=FONT_MONO, size=9, color=ROSSO,
                 uppercase=True, letter_spacing=2)
        add_text(s, x + Inches(0.25), cy + Inches(0.6), col_w - Inches(0.5), Inches(1.2),
                 h3, font=FONT_DISPLAY, size=22, color=INK, line_spacing=1)
        add_text(s, x + Inches(0.25), cy + Inches(1.75), col_w - Inches(0.5), Inches(0.85),
                 body, font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)
        add_text(s, x + Inches(0.25), cy + ch - Inches(0.35), col_w, Inches(0.3),
                 fn, font=FONT_MONO, size=7.5, color=INK_MUTE,
                 uppercase=True, letter_spacing=2)
    box_y = Inches(5.85)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(1.0), fill=PAPER)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.15), Inches(2.4), Inches(0.4),
             "Per il team:",
             font=FONT_MONO, size=8.5, color=ROSSO, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(3.2), box_y + Inches(0.15), Inches(9.4), Inches(0.8),
             "Questi sono i temi culturali nella testa dei vostri prospect. Vogliono studiare moda in un mondo che mette in discussione il consumo ostentato e premia l'autenticità. Il vostro storytelling deve dialogare con questo, non ignorarlo.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.4)


def slide_div_p5(prs):
    section_divider(prs, "05", "Parte 5",
                    [("Focus Marangoni:\nla scuola dentro\nquesto ", "r"),
                     ("ecosistema", "i"), (".", "r")],
                    "Come sceglie un prospect oggi · benchmark competitor · case higher ed · stack mentale.",
                    "§ 05 / 05", "Parte 5 di 5")


def slide_24_scelgono(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 05 · Il percorso decisionale 2026",
               "Parte 5 · Focus Marangoni", "N° 024 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(8),
            "Come scelgono una scuola di moda nel 2026")
    title_block(s, MX, Inches(1.3), Inches(6.5),
                [("Il prospect di oggi tocca ", "r"), ("8-12", "i"),
                 ("\npunti di contatto.", "r")], base_size=36, line_spacing=0.95)
    add_text(s, MX, Inches(3.2), Inches(6.5), Inches(1.5),
             "Sito · IG · YouTube · TikTok · Google · ChatGPT · recensioni · video alumni · evento · WhatsApp. Tutta la sequenza deve esistere e funzionare — e tutta deve dire la stessa cosa, perché gli studenti confrontano in tempo reale, in tre app aperte contemporaneamente.",
             font=FONT_BODY, size=11, color=INK_2, line_spacing=1.4)
    add_text(s, MX, Inches(4.8), Inches(6.5), Inches(1.4),
             "In 9 mesi — da primavera 2025 a febbraio 2026 — gli studenti high-school che usano AI nella scelta del college sono quasi raddoppiati. E già il 18% ha tolto una scuola dalla shortlist a causa di quello che AI ha raccontato su di lei.",
             font=FONT_BODY_IT, size=11, color=INK_2, italic=True, line_spacing=1.4)
    # Right
    items = [("46%", "High schooler usa AI nella college search (EAB 2026) — era 26% primavera 2025"),
             ("62%", "Studenti usa AI per identificare college 'good fit'"),
             ("34% / 18%", "Interesse cresciuto grazie AI · scuole rimosse dalla shortlist"),
             ("57%", "Studenti college che usano AI nei coursework almeno settimanalmente"),
             ("90%+", "Adolescenti USA usa social ogni giorno; 56% del social conta all'inizio del processo"),
             ("77%", "Usa virtual tour · 1 su 5: aumenta significativamente probabilità di candidarsi")]
    rx = Inches(7.4); ry = Inches(1.0); row_h = Inches(0.8)
    for big, lab in items:
        add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.3)
        accent = big in ("46%", "62%", "34% / 18%")
        add_text(s, rx, ry + Inches(0.1), Inches(1.7), Inches(0.5),
                 big, font=FONT_DISPLAY, size=18, color=ROSSO if accent else INK,
                 line_spacing=1)
        add_text(s, rx + Inches(1.8), ry + Inches(0.13), Inches(3.5), Inches(0.65),
                 lab, font=FONT_BODY, size=9, color=INK_2, line_spacing=1.35)
        ry += row_h
    add_hline(s, rx, ry, Inches(5.3), color=INK, width_pt=0.3)
    source_line(s, MX, Inches(6.7), SW - 2*MX,
                "EAB national survey feb 2026 · Lumina-Gallup 2026 · RNL E-Expectations 2025")


def slide_25_benchmark(prs):
    s = add_slide(prs, 0, PAPER_3)
    add_chrome(s, "PoliMi × Marangoni", "§ 05 · Benchmark social aprile 2026",
               "Parte 5 · Focus Marangoni", "N° 025 / 028")
    eyebrow(s, MX, Inches(0.95), Inches(10),
            "Marangoni vs competitor — con colonna YouTube")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Dove siamo,\ndove sono ", "r"), ("gli altri", "i"), (".", "r")],
                base_size=38, line_spacing=0.95)
    # Table
    tx = MX; ty = Inches(3.6)
    headers = ["Scuola", "Instagram (HQ)", "TikTok", "YouTube (sub)", "Watch time"]
    col_widths = [Inches(3.0), Inches(2.4), Inches(2.6), Inches(2.4), Inches(1.7)]
    rows = [("Istituto Marangoni", "328K", "175,5K (1,6M like)", "— da rilevare", "— da rilevare", True),
            ("London College of Fashion", "209K", "n/d", "— da rilevare", "—", False),
            ("Parsons", "175K", "n/d", "~50K", "medio", False),
            ("Central Saint Martins", "164K", "minima", "~80K", "alto", False),
            ("Polimoda", "123K", "29K", "— da rilevare", "—", False),
            ("IED", "120K", "165,5K (788,8K like)", "— da rilevare", "—", False)]
    # Header row
    cx = tx
    for i, h in enumerate(headers):
        accent = i >= 3
        add_rect(s, cx, ty, col_widths[i], Inches(0.35),
                 fill=ROSSO if accent else INK)
        add_text(s, cx + Inches(0.1), ty + Inches(0.08), col_widths[i], Inches(0.25),
                 h, font=FONT_MONO, size=9, color=PAPER, uppercase=True, letter_spacing=2)
        cx += col_widths[i]
    # Body rows
    ry = ty + Inches(0.35)
    for row_data in rows:
        is_us = row_data[-1]
        cx = tx
        bg = PAPER_2 if is_us else PAPER
        for i, v in enumerate(row_data[:-1]):
            add_rect(s, cx, ry, col_widths[i], Inches(0.42), fill=bg,
                     line=RULE, line_w=0.3)
            add_text(s, cx + Inches(0.1), ry + Inches(0.1), col_widths[i] - Inches(0.1),
                     Inches(0.3), v, font=FONT_BODY_BOLD if is_us and i==0 else FONT_BODY,
                     size=10, color=INK, bold=(is_us and i==0))
            cx += col_widths[i]
        ry += Inches(0.42)
    # Try box
    box_y = Inches(6.2)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.7), fill=INK)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.1), Inches(2), Inches(0.3),
             "[Prova ora]", font=FONT_MONO, size=9, color=GOLD,
             uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(2), box_y + Inches(0.12), Inches(10.8), Inches(0.55),
             "Aprite live in aula i canali YouTube di Parsons, CSM, LCF, Polimoda, IED e Marangoni. Confrontate: numero video pubblicati ultimi 30 giorni, tipologia, media view, presenza Shorts, qualità thumbnail.",
             font=FONT_BODY, size=10, color=PAPER, line_spacing=1.4)


def slide_26_higher_ed(prs):
    s = add_slide(prs, 0, PAPER)
    add_chrome(s, "PoliMi × Marangoni", "§ 05 · Pattern higher-ed replicabili",
               "Parte 5 · Focus Marangoni", "N° 026 / 028")
    eyebrow(s, MX, Inches(0.85), Inches(10),
            "Come usano YouTube le scuole che convertono prospect Gen Z/Alpha")
    title_block(s, MX, Inches(1.2), Inches(12.2),
                [("Tre ", "r"), ("pattern", "i"), (" replicabili.", "r")],
                base_size=36, line_spacing=1.0)
    add_text(s, MX, Inches(2.3), SW - 2*MX, Inches(0.85),
             "Le scuole che fanno funzionare YouTube hanno smesso di pensarlo come 'il canale del campus tour ufficiale'. Lo trattano come un giornale di formato: una rubrica fissa, un'uscita prevedibile, un volto riconoscibile.",
             font=FONT_BODY, size=11, color=INK_2, line_spacing=1.4)
    cards = [("SCAD\n(peer Marangoni)", "Hub creative careers",
              "Canale ufficiale @aboutscad come hub di student work, fashion shows e SCADpro projects. Integrazione con corso accademico Social Strategy (SOCL 330/430): gli studenti co-producono il canale.",
              "164K", "follower LinkedIn · benchmark creative careers 2025-26"),
             ("Cambridge +\n'Oliver's Oxford'", "Peer interview format",
              "Studente content creator con interviste on-campus stile 'street interview' (TikTok+YouTube). Format adottato come reference dagli uffici comms.",
              "1,5M+", "view YouTube · format-of-record per UK universities"),
             ("UCL · NYU Tisch ·\nDomestika", "Format ricorrenti + cadenza",
              "UCL 100K+ sub (mix tour+lecture+alumni). NYU Tisch 'What I learned at Tisch' settimanale. Domestika: pillole gratuite → trailer del corso a pagamento.",
              "Driver #1", "'Open Day request' dal canale · alta retention serie")]
    cx_start = MX; cy = Inches(3.3); col_w = Inches(4.1); ch = Inches(2.5); gap = Inches(0.1)
    for i, (name, tag, action, val, sub) in enumerate(cards):
        x = cx_start + i * (col_w + gap)
        add_rect(s, x, cy, col_w, ch, fill=PAPER_3)
        add_text(s, x + Inches(0.25), cy + Inches(0.15), col_w - Inches(0.5), Inches(0.65),
                 name, font=FONT_DISPLAY, size=15, color=INK, line_spacing=1)
        add_text(s, x + Inches(0.25), cy + Inches(0.85), col_w, Inches(0.3),
                 tag, font=FONT_MONO, size=8, color=ROSSO, uppercase=True, letter_spacing=2)
        add_text(s, x + Inches(0.25), cy + Inches(1.2), col_w - Inches(0.5), Inches(1),
                 action, font=FONT_BODY, size=9.5, color=INK_2, line_spacing=1.35)
        add_text(s, x + Inches(0.25), cy + ch - Inches(0.7), col_w, Inches(0.4),
                 val, font=FONT_DISPLAY, size=18, color=ROSSO)
        add_text(s, x + Inches(0.25), cy + ch - Inches(0.35), col_w - Inches(0.5), Inches(0.4),
                 sub, font=FONT_MONO, size=7.5, color=INK_MUTE, uppercase=True, letter_spacing=2)
    add_text(s, MX, Inches(6.0), SW - 2*MX, Inches(0.5),
             "Il caso più replicabile per Marangoni è SCAD: hanno preso un corso accademico (Social Strategy) e l'hanno collegato alla produzione del canale ufficiale.",
             font=FONT_BODY, size=10, color=INK_2, line_spacing=1.35)
    box_y = Inches(6.4)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.55), fill=INK)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.1), Inches(2.5), Inches(0.3),
             "Tre cose in comune:", font=FONT_MONO, size=8.5,
             color=GOLD, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(3), box_y + Inches(0.1), Inches(9.5), Inches(0.4),
             "1. Format ricorrenti con nome  ·  2. Cadenza prevedibile  ·  3. Callback espliciti alla landing.",
             font=FONT_BODY, size=10, color=PAPER, line_spacing=1.3)


def slide_27_stack(prs):
    s = add_slide(prs, 0, PAPER_2)
    add_chrome(s, "PoliMi × Marangoni", "§ 05 · Stack mentale 90 giorni",
               "Parte 5 · Focus Marangoni", "N° 027 / 028")
    eyebrow(s, MX, Inches(0.85), Inches(8), "Cosa portate al Modulo 4")
    title_block(s, MX, Inches(1.2), Inches(12.2),
                [("Lo stack mentale per i prossimi ", "r"), ("90 giorni", "i"), (".", "r")],
                base_size=36, line_spacing=1.0)
    items = [("Audience", "Gen Alpha 11-16 = pipeline Foundation/BA 2027-2030. 68% usa YouTube regolarmente, 21% (7-9) vs 46% (13-14) usa TikTok."),
             ("Channel", "YouTube → TikTok → Instagram → LinkedIn. YouTube entertainment + edu + GEO; TikTok scoperta peer; IG validation; LinkedIn faculty/industry."),
             ("Content", "Format ricorrenti con nome: 'Day at Marangoni', 'What I learned in BA Fashion Styling', 'Crit Wednesday'. Cadenza settimanale o bisettimanale."),
             ("Tone", "Authentic-first · trasparente · peer-driven. Mensa col telefono batte drone sul rooftop. Studente terzo anno batte voice-over. Prezzo dichiarato batte 'richiedi info'."),
             ("Toolkit", "Veo 3.1 · HeyGen · Synthesia · Opus Clip · Captions · Descript · ElevenLabs · Canva AI. Stack base < €200/mese, copre 70% produzione."),
             ("Misura", "Watch time medio · retention >50% · CTR thumbnail >6% · application-start tracciate dal canale YouTube.")]
    ly = Inches(2.6); row_h = Inches(0.65)
    for n, t in items:
        add_hline(s, MX, ly, SW - 2*MX, color=INK, width_pt=0.4)
        add_text(s, MX, ly + Inches(0.18), Inches(1.5), Inches(0.3),
                 n, font=FONT_MONO, size=10, color=ROSSO,
                 uppercase=True, letter_spacing=2)
        add_text(s, MX + Inches(1.7), ly + Inches(0.15), Inches(11.0), Inches(0.45),
                 t, font=FONT_BODY, size=10.5, color=INK, line_spacing=1.35)
        ly += row_h
    add_hline(s, MX, ly, SW - 2*MX, color=INK, width_pt=0.4)
    box_y = Inches(6.6)
    add_rect(s, MX, box_y, SW - 2*MX, Inches(0.45), fill=INK)
    add_text(s, MX + Inches(0.25), box_y + Inches(0.08), Inches(3.5), Inches(0.3),
             "Lunedì mattina (3 azioni · 30 min):",
             font=FONT_MONO, size=8.5, color=GOLD, uppercase=True, letter_spacing=2)
    add_text(s, MX + Inches(4), box_y + Inches(0.1), Inches(9.0), Inches(0.3),
             "1. Audit canale  ·  2. 3 studenti del 3° anno che postano  ·  3. Brief al team: 1 format ricorrente × 8 settimane.",
             font=FONT_BODY, size=9.5, color=PAPER, line_spacing=1.3)


def slide_28_closing(prs):
    s = add_slide(prs, 0, INK)
    add_chrome(s, "PoliMi × Marangoni", "Chiusura · Modulo 1",
               "Modulo 1 · End", "N° 028 / 028", on_dark=True)
    eyebrow(s, MX, Inches(0.95), Inches(8),
            "Cinque cose da ricordare lunedì mattina")
    title_block(s, MX, Inches(1.3), Inches(12.2),
                [("Cosa portate\n", "r"), ("a casa", "i"), (".", "r")],
                base_size=60, color=PAPER, italic_color=GOLD, line_spacing=0.92)
    add_rich(s, MX, Inches(3.3), SW - 2*MX, Inches(0.6), [
        {"text": "«Per una scuola di moda, oggi, la presenza video non è marketing — è ",
         "font": FONT_DISPLAY_IT, "size": 16, "color": RGBColor(0xE6,0xE6,0xE6), "italic": True},
        {"text": "admissions", "font": FONT_DISPLAY_IT, "size": 16, "color": GOLD,
         "italic": True},
        {"text": ".»", "font": FONT_DISPLAY_IT, "size": 16, "color": RGBColor(0xE6,0xE6,0xE6),
         "italic": True},
    ])
    closing = [
        "L'attenzione è la valuta più scarsa: 47 secondi. Tutto va progettato per resistere ai primi 30 secondi.",
        "La Gen Alpha vive su YouTube — piattaforma #1 per dominanza, watch time, ruolo cross-formato.",
        "L'AI è un assistente del team, non un sostituto. Outreach + content production sì, finti studenti no.",
        "Trasparenza > patinatura. Il 'promo video' si riconosce e si bypassa.",
        "Per una scuola di moda oggi, la presenza video non è marketing — è admissions."
    ]
    ly = Inches(4.0); row_h = Inches(0.5)
    for i, t in enumerate(closing):
        add_hline(s, MX, ly, SW - 2*MX,
                  color=RGBColor(0x55,0x55,0x55), width_pt=0.3)
        add_text(s, MX, ly + Inches(0.13), Inches(0.6), Inches(0.3),
                 f"0{i+1}", font=FONT_MONO, size=9, color=GOLD, letter_spacing=2)
        add_text(s, MX + Inches(0.7), ly + Inches(0.12), Inches(11.8), Inches(0.4),
                 t, font=FONT_BODY, size=11, color=PAPER, line_spacing=1.35)
        ly += row_h
    add_hline(s, MX, ly, SW - 2*MX, color=RGBColor(0x55,0x55,0x55), width_pt=0.3)
    add_text(s, MX, Inches(6.55), Inches(9), Inches(0.4),
             "Nel Modulo 4 trasformiamo questo schema in stack tecnico (SEO, GEO, YouTube SEO, Martech, AI generativa) e roadmap 30/60/90 giorni.",
             font=FONT_DISPLAY_IT, size=12, color=RGBColor(0xE6,0xE6,0xE6),
             italic=True, line_spacing=1.4)
    add_text(s, Inches(10), Inches(6.55), Inches(3.0), Inches(0.4),
             "→ Continua\nnel prossimo modulo",
             font=FONT_MONO, size=9, color=GOLD, align="right",
             uppercase=True, letter_spacing=2, line_spacing=1.35)


# ============================================================
# BUILD
# ============================================================
def build():
    prs = Presentation(TEMPLATE)
    remove_all_slides(prs)
    builders = [
        slide_01_cover, slide_02_objectives, slide_03_question,
        slide_div_p1, slide_04_47sec, slide_05_tempo_social,
        slide_06_gen_alpha, slide_07_news, slide_08_volume,
        slide_div_p2, slide_09_tre_logiche, slide_10_youtube_hero,
        slide_11_networking, slide_12_discovery, slide_13_dove_cerca,
        slide_14_case_edu, slide_15_youtube_fashion,
        slide_div_p3, slide_16_soldi, slide_17_creator,
        slide_18_edu_creator, slide_19_scuole,
        slide_div_p4, slide_20_funnel, slide_21_fiducia,
        slide_22_authenticity, slide_23_trend,
        slide_div_p5, slide_24_scelgono, slide_25_benchmark,
        slide_26_higher_ed, slide_27_stack, slide_28_closing,
    ]
    for fn in builders:
        fn(prs)
    prs.save(OUT)
    print(f"Saved {OUT}")
    print(f"Slides created: {len(builders)}")


if __name__ == "__main__":
    build()
