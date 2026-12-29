#!/usr/bin/env python3
"""Build a 3-slide 16:9 PowerPoint case study: Organizational Chart Design."""

from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

OUT_DIR = Path("/home/brian/workspace/aaron/site/assets/org-chart")
OUT_PPTX = OUT_DIR / "org-chart.pptx"

# Slide dimensions (16:9 widescreen)
SW = 13.333
SH = 7.5

# Fonts (installed Linux system fonts)
FONT_SANS = "Noto Sans"
FONT_MONO = "JetBrainsMono NF"

# Palette: Clean Architectural Slate & Teal
CANVAS = RGBColor(0xF6, 0xF8, 0xF9)      # #F6F8F9
WHITE = RGBColor(0xFF, 0xFF, 0xFF)       # #FFFFFF
INK = RGBColor(0x18, 0x20, 0x26)         # #182026
INK_PILL = RGBColor(0x2B, 0x37, 0x41)    # #2B3741
SLATE = RGBColor(0x52, 0x60, 0x6D)       # #52606D
SLATE_LIGHT = RGBColor(0x7B, 0x87, 0x94) # #7B8794
TEAL = RGBColor(0x0F, 0x6D, 0x6E)        # #0F6D6E
TEAL_DARK = RGBColor(0x0A, 0x52, 0x53)   # #0A5253
TEAL_TINT = RGBColor(0xE6, 0xF2, 0xF2)   # #E6F2F2
AMBER = RGBColor(0xB4, 0x53, 0x09)       # #B45309
AMBER_TINT = RGBColor(0xFD, 0xF5, 0xEC)  # #FDF5EC
HAIRLINE = RGBColor(0xD5, 0xDC, 0xE0)    # #D5DCE0
PANEL_ALT = RGBColor(0xF0, 0xF3, 0xF5)   # #F0F3F5
SOFT_TEXT = RGBColor(0xD8, 0xE1, 0xE6)   # #D8E1E6
TEAL_SUB = RGBColor(0xD3, 0xEA, 0xEA)    # #D3EAEA

# Intentionally clashing fills ONLY for Slide 2 "BEFORE" bad SmartArt mockup
BAD_BLUE = RGBColor(0x2E, 0x75, 0xB6)
BAD_GREEN = RGBColor(0x70, 0xAD, 0x47)
BAD_ORANGE = RGBColor(0xED, 0x7D, 0x31)
BAD_PURPLE = RGBColor(0x70, 0x30, 0xA0)
BAD_YELLOW = RGBColor(0xFF, 0xC0, 0x00)
BAD_PINK = RGBColor(0xD9, 0x4A, 0x6A)
BAD_CYAN = RGBColor(0x00, 0xB0, 0xF0)
BAD_GRAY = RGBColor(0xA5, 0xA5, 0xA5)
BAD_RED = RGBColor(0xC0, 0x00, 0x00)


def strip_shadow(shape):
    """Force zero drop shadow in PowerPoint and LibreOffice."""
    shape.shadow.inherit = False
    el = shape._element
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        for old in spPr.findall(qn("a:effectLst")):
            spPr.remove(old)
        etree.SubElement(spPr, qn("a:effectLst"))
    style = el.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")


def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(
    slide, x, y, w, h, fill=None, line_color=None, line_pt=0.75,
    rounded=False, radius=0.04, dashed=False,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    s = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        s.adjustments[0] = radius
    if fill is not None:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line_color is not None:
        s.line.color.rgb = line_color
        s.line.width = Pt(line_pt)
        if dashed:
            ln = s._element.find(qn("p:spPr")).find(qn("a:ln"))
            if ln is not None:
                for old in ln.findall(qn("a:prstDash")):
                    ln.remove(old)
                pd = etree.SubElement(ln, qn("a:prstDash"))
                pd.set("val", "dash")
    else:
        s.line.fill.background()
    strip_shadow(s)
    return s


def add_oval(slide, x, y, w, h, fill=None, line_color=None, line_pt=0.75):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is not None:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line_color is not None:
        s.line.color.rgb = line_color
        s.line.width = Pt(line_pt)
    else:
        s.line.fill.background()
    strip_shadow(s)
    return s


def add_line(slide, x1, y1, x2, y2, color=INK, pt=1.5, dashed=False):
    c = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    c.line.color.rgb = color
    c.line.width = Pt(pt)
    if dashed:
        ln = c._element.find(qn("p:spPr")).find(qn("a:ln"))
        if ln is not None:
            for old in ln.findall(qn("a:prstDash")):
                ln.remove(old)
            pd = etree.SubElement(ln, qn("a:prstDash"))
            pd.set("val", "dash")
    strip_shadow(c)
    return c


def add_hline_bar(slide, x, y, length, thickness_pt=1.5, color=INK):
    t = thickness_pt / 72.0
    return add_rect(slide, x, y - t / 2.0, length, t, fill=color)


def add_vline_bar(slide, x, y, length, thickness_pt=1.5, color=INK):
    t = thickness_pt / 72.0
    return add_rect(slide, x - t / 2.0, y, t, length, fill=color)


def add_textbox(
    slide, x, y, w, h, text, font=FONT_SANS, size=12, color=INK,
    bold=False, italic=False, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
    line_spacing=1.15, space_after=0, margin_lr=0.0, margin_tb=0.0,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = line
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    strip_shadow(tb)
    return tb


def add_pill(
    slide, x, y, w, h, text, fill=TEAL_TINT, text_color=TEAL,
    border_color=None, border_pt=0.6, font_size=7.0, bold=False,
):
    rect = add_rect(
        slide, x, y, w, h, fill=fill, line_color=border_color,
        line_pt=border_pt, rounded=True, radius=0.22,
    )
    add_textbox(
        slide, x, y, w, h, text, font=FONT_MONO, size=font_size,
        color=text_color, bold=bold, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    return rect


def add_header(slide, eyebrow, headline):
    # Subtle full-width top teal bar
    add_rect(slide, 0, 0, SW, 0.055, fill=TEAL)
    add_rect(slide, 0.65, 0.37, 0.08, 0.08, fill=TEAL)
    add_textbox(
        slide, 0.80, 0.31, 6.0, 0.22, eyebrow,
        font=FONT_MONO, size=8.0, color=TEAL, bold=True, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, 0.65, 0.54, 12.03, 0.52, headline,
        font=FONT_SANS, size=23.5, color=INK, bold=True, valign=MSO_ANCHOR.MIDDLE,
    )
    add_rect(slide, 0.65, 1.15, 12.033, 0.012, fill=HAIRLINE)


def add_footer(slide, page_str):
    add_rect(slide, 0.65, 6.99, 12.033, 0.01, fill=HAIRLINE)
    add_textbox(
        slide, 0.65, 7.06, 8.0, 0.26,
        "NORTHSTAR HOLDINGS  ·  ORGANIZATIONAL ARCHITECTURE",
        font=FONT_MONO, size=7.2, color=SLATE_LIGHT, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, 11.4, 7.06, 1.283, 0.26,
        page_str, font=FONT_MONO, size=7.5, color=SLATE,
        bold=True, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
    )


def build_slide_1(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, CANVAS)

    # Top accent bar
    add_rect(slide, 0, 0, SW, 0.07, fill=TEAL)

    # Left editorial block
    add_rect(slide, 0.65, 1.20, 0.10, 0.10, fill=TEAL)
    add_textbox(
        slide, 0.84, 1.13, 6.8, 0.24,
        "NORTHSTAR HOLDINGS  ·  ORGANIZATIONAL ARCHITECTURE",
        font=FONT_MONO, size=8.5, color=TEAL, bold=True, valign=MSO_ANCHOR.MIDDLE,
    )

    add_textbox(
        slide, 0.65, 1.56, 7.10, 1.98,
        "Designing Clear\nOrganizational Charts for\nPost-Merger Leadership",
        font=FONT_SANS, size=34.0, color=INK, bold=True, line_spacing=1.10,
    )

    # Short crisp divider rule
    add_rect(slide, 0.65, 3.74, 0.85, 0.045, fill=TEAL)

    add_textbox(
        slide, 0.65, 4.02, 6.75, 0.90,
        "Turning complex reporting lines and matrix accountability\ninto an immediately scannable executive hierarchy.",
        font=FONT_SANS, size=14.8, color=SLATE, line_spacing=1.35,
    )

    add_textbox(
        slide, 0.65, 4.96, 6.8, 0.28,
        "PRESENTATION DESIGN CASE STUDY   ·   EXECUTIVE BRIEFING SYSTEM",
        font=FONT_MONO, size=7.6, color=SLATE_LIGHT,
    )

    # Right minimalist architectural cover graphic (flat abstract 3-tier org motif)
    px, py, pw, ph = 8.20, 1.14, 4.48, 3.92
    add_rect(slide, px, py, pw, ph, fill=WHITE, line_color=HAIRLINE, line_pt=0.85)
    add_rect(slide, px, py, pw, 0.05, fill=INK)
    add_textbox(
        slide, px + 0.26, py + 0.20, 3.2, 0.22,
        "HIERARCHY BLUEPRINT · 3 TIERS",
        font=FONT_MONO, size=7.0, color=SLATE_LIGHT,
    )
    add_pill(
        slide, px + pw - 0.94, py + 0.17, 0.68, 0.24,
        "16 : 9", fill=TEAL_TINT, text_color=TEAL, font_size=6.5, bold=True,
    )

    # Minimalist diagram inside cover frame
    cx = px + pw / 2.0  # 10.44
    # Tier 1 node
    t1_w, t1_h, t1_y = 1.46, 0.50, py + 0.72
    t1_x = cx - t1_w / 2.0 - 0.42
    add_rect(slide, t1_x, t1_y, t1_w, t1_h, fill=INK)
    add_rect(slide, t1_x + 0.16, t1_y + 0.16, 0.66, 0.06, fill=WHITE)
    add_rect(slide, t1_x + 0.16, t1_y + 0.28, 0.98, 0.045, fill=SLATE_LIGHT)

    # Advisory dotted-line mini node
    adv_x, adv_y, adv_w, adv_h = t1_x + t1_w + 0.42, t1_y + 0.04, 1.06, 0.42
    add_line(
        slide, t1_x + t1_w, t1_y + t1_h / 2.0, adv_x, adv_y + adv_h / 2.0,
        color=AMBER, pt=1.35, dashed=True,
    )
    add_rect(
        slide, adv_x, adv_y, adv_w, adv_h,
        fill=AMBER_TINT, line_color=AMBER, line_pt=0.9, dashed=True,
    )
    add_rect(slide, adv_x + 0.14, adv_y + 0.14, 0.56, 0.05, fill=AMBER)
    add_rect(slide, adv_x + 0.14, adv_y + 0.25, 0.74, 0.04, fill=SLATE_LIGHT)

    # Trunk from T1 to T2 rail
    t1_cx = t1_x + t1_w / 2.0
    t2_y = t1_y + t1_h + 0.50
    rail_y = t1_y + t1_h + 0.26
    add_vline_bar(slide, t1_cx, t1_y + t1_h, rail_y - (t1_y + t1_h), 1.5, INK)

    # 3 Tier 2 nodes
    t2_w, t2_h, gap = 1.14, 0.46, 0.24
    start_x = cx - (3 * t2_w + 2 * gap) / 2.0
    t2_centers = [start_x + i * (t2_w + gap) + t2_w / 2.0 for i in range(3)]
    add_hline_bar(slide, t2_centers[0], rail_y, t2_centers[-1] - t2_centers[0], 1.5, INK)

    for i in range(3):
        nx = start_x + i * (t2_w + gap)
        ncx = t2_centers[i]
        add_vline_bar(slide, ncx, rail_y, t2_y - rail_y, 1.5, INK)
        add_rect(slide, nx, t2_y, t2_w, t2_h, fill=TEAL)
        add_rect(slide, nx + 0.14, t2_y + 0.14, 0.62, 0.055, fill=WHITE)
        add_rect(slide, nx + 0.14, t2_y + 0.26, 0.44, 0.045, fill=TEAL_SUB)

        # 2 Tier 3 stacked mini cards with left spine
        spine_x = nx + 0.11
        t3_w, t3_h = t2_w - 0.22, 0.38
        t3_y1 = t2_y + t2_h + 0.22
        t3_y2 = t3_y1 + t3_h + 0.14
        add_vline_bar(slide, spine_x, t2_y + t2_h, (t3_y2 + t3_h / 2.0) - (t2_y + t2_h), 1.2, SLATE)
        for ty in (t3_y1, t3_y2):
            add_hline_bar(slide, spine_x, ty + t3_h / 2.0, 0.11, 1.2, SLATE)
            add_rect(slide, nx + 0.22, ty, t3_w, t3_h, fill=WHITE, line_color=HAIRLINE, line_pt=0.75)
            add_rect(slide, nx + 0.22, ty, 0.045, t3_h, fill=TEAL)
            add_rect(slide, nx + 0.35, ty + 0.12, 0.48, 0.045, fill=INK)
            add_rect(slide, nx + 0.35, ty + 0.22, 0.32, 0.035, fill=SLATE_LIGHT)

    # Subtle bottom legend inside cover blueprint frame
    add_rect(slide, px + 0.26, py + ph - 0.50, pw - 0.52, 0.01, fill=HAIRLINE)
    add_rect(slide, px + 0.26, py + ph - 0.30, 0.14, 0.09, fill=INK)
    add_textbox(slide, px + 0.45, py + ph - 0.35, 0.65, 0.19, "TIER 1", font=FONT_MONO, size=6.2, color=SLATE, valign=MSO_ANCHOR.MIDDLE)
    add_rect(slide, px + 1.18, py + ph - 0.30, 0.14, 0.09, fill=TEAL)
    add_textbox(slide, px + 1.37, py + ph - 0.35, 0.65, 0.19, "TIER 2", font=FONT_MONO, size=6.2, color=SLATE, valign=MSO_ANCHOR.MIDDLE)
    add_rect(slide, px + 2.10, py + ph - 0.30, 0.14, 0.09, fill=WHITE, line_color=HAIRLINE, line_pt=0.75)
    add_textbox(slide, px + 2.29, py + ph - 0.35, 0.65, 0.19, "TIER 3", font=FONT_MONO, size=6.2, color=SLATE, valign=MSO_ANCHOR.MIDDLE)
    add_line(slide, px + 3.04, py + ph - 0.255, px + 3.32, py + ph - 0.255, color=AMBER, pt=1.2, dashed=True)
    add_textbox(slide, px + 3.38, py + ph - 0.35, 0.85, 0.19, "ADVISORY", font=FONT_MONO, size=6.2, color=AMBER, valign=MSO_ANCHOR.MIDDLE)

    # Bottom 3-KPI strip
    kx, ky, kw, kh = 0.65, 5.56, 12.033, 1.24
    add_rect(slide, kx, ky, kw, kh, fill=WHITE, line_color=HAIRLINE, line_pt=0.85)
    add_rect(slide, kx, ky, kw, 0.045, fill=INK)

    kpis = [
        ("420", "Team Members Mapped", "FULL POST-MERGER ROSTER", INK),
        ("3 Tiers", "Clear Reporting Depth", "SCANNABLE AT A GLANCE", TEAL),
        ("4 Divisions", "Unified Post-Merger", "SINGLE GOVERNANCE MODEL", INK),
    ]
    col_w = kw / 3.0
    for i, (num, label, sub, num_color) in enumerate(kpis):
        cx_i = kx + i * col_w
        if i > 0:
            add_rect(slide, cx_i, ky + 0.24, 0.012, kh - 0.44, fill=HAIRLINE)
        add_textbox(
            slide, cx_i + 0.42, ky + 0.18, col_w - 0.6, 0.56,
            num, font=FONT_SANS, size=31.0, color=num_color, bold=True, valign=MSO_ANCHOR.MIDDLE,
        )
        add_textbox(
            slide, cx_i + 0.42, ky + 0.72, col_w - 0.6, 0.24,
            label, font=FONT_SANS, size=11.0, color=SLATE, bold=False,
        )
        add_textbox(
            slide, cx_i + 0.42, ky + 0.94, col_w - 0.6, 0.20,
            sub, font=FONT_MONO, size=6.8, color=SLATE_LIGHT,
        )

    add_footer(slide, "01 / 03")


def draw_bad_smartart(slide, bx, by, bw, bh):
    """Realistic intentionally cluttered default SmartArt org chart."""
    # Inner framed canvas to keep messy diagram neatly contained
    add_rect(slide, bx, by, bw, bh, fill=PANEL_ALT, line_color=HAIRLINE, line_pt=0.6)

    # Bad uneven boxes (x, y, w, h, fill, text_color, text, font_pt)
    boxes = [
        (bx + 1.05, by + 0.20, 1.58, 0.46, BAD_BLUE, WHITE, "CEO / Managing\nPartner (Northstar)", 6.8),
        (bx + 2.86, by + 0.14, 0.92, 0.60, BAD_RED, WHITE, "Board?\nAudit Comm.\n(Dotted??)", 6.0),
        (bx + 0.16, by + 0.98, 1.16, 0.36, BAD_ORANGE, WHITE, "General Counsel", 6.2),
        (bx + 1.38, by + 0.90, 0.94, 0.64, BAD_GREEN, WHITE, "COO\nOperations\n(195 staff!!)", 6.3),
        (bx + 2.46, by + 1.08, 1.24, 0.36, BAD_PURPLE, WHITE, "CFO / Finance Dept.", 6.2),
        (bx + 0.12, by + 1.72, 0.90, 0.56, BAD_YELLOW, INK, "Regulatory &\nCompliance\nTeam", 5.8),
        (bx + 1.06, by + 1.88, 0.80, 0.32, BAD_CYAN, INK, "Contracts", 5.9),
        (bx + 1.92, by + 1.74, 1.08, 0.60, BAD_PINK, WHITE, "Client Delivery\n& Eng. (East/West)", 5.8),
        (bx + 3.06, by + 1.84, 0.78, 0.48, BAD_GRAY, WHITE, "IT & HR\nShared", 5.7),
        (bx + 0.30, by + 2.66, 1.18, 0.38, BAD_GREEN, WHITE, "FP&A Reporting (46)", 5.8),
        (bx + 1.66, by + 2.58, 0.98, 0.56, BAD_BLUE, WHITE, "Treasury, Tax\n& Payroll", 5.8),
        (bx + 2.82, by + 2.74, 0.96, 0.34, BAD_ORANGE, WHITE, "Legacy Ops*", 5.8),
        (bx + 0.80, by + 3.30, 1.64, 0.34, BAD_PURPLE, WHITE, "Integration PMO (Temp / Matrix)", 5.7),
        (bx + 2.68, by + 3.26, 0.98, 0.44, BAD_YELLOW, INK, "External\nAdvisors", 5.7),
    ]

    # Messy diagonal & crossing connector lines drawn BEHIND boxes
    lines = [
        (bx + 1.84, by + 0.66, bx + 0.74, by + 0.98, RGBColor(0x55, 0x55, 0x55), 1.3, False),
        (bx + 1.84, by + 0.66, bx + 1.85, by + 0.90, RGBColor(0x55, 0x55, 0x55), 1.3, False),
        (bx + 1.84, by + 0.66, bx + 3.08, by + 1.08, RGBColor(0x55, 0x55, 0x55), 1.3, False),
        (bx + 2.63, by + 0.43, bx + 2.86, by + 0.44, BAD_RED, 1.4, False),
        (bx + 0.74, by + 1.34, bx + 0.57, by + 1.72, RGBColor(0x44, 0x44, 0x44), 1.2, False),
        (bx + 0.74, by + 1.34, bx + 1.46, by + 1.88, RGBColor(0x44, 0x44, 0x44), 1.2, False),
        (bx + 1.85, by + 1.54, bx + 2.46, by + 1.74, RGBColor(0x44, 0x44, 0x44), 1.2, False),
        (bx + 1.85, by + 1.54, bx + 3.45, by + 1.84, RGBColor(0x44, 0x44, 0x44), 1.2, False),
        (bx + 3.08, by + 1.44, bx + 0.89, by + 2.66, BAD_PURPLE, 1.1, False),
        (bx + 3.08, by + 1.44, bx + 2.15, by + 2.58, BAD_PURPLE, 1.1, False),
        (bx + 3.08, by + 1.44, bx + 3.30, by + 2.74, BAD_PURPLE, 1.1, False),
        (bx + 1.85, by + 1.54, bx + 1.62, by + 3.30, BAD_RED, 1.0, True),
        (bx + 3.32, by + 0.74, bx + 3.17, by + 3.26, BAD_ORANGE, 1.0, True),
        (bx + 0.57, by + 2.28, bx + 1.62, by + 3.30, RGBColor(0x66, 0x66, 0x66), 1.0, False),
    ]
    for x1, y1, x2, y2, col, pt, dashed in lines:
        add_line(slide, x1, y1, x2, y2, color=col, pt=pt, dashed=dashed)

    for x, y, w, h, fill, tc, text, fpt in boxes:
        add_rect(slide, x, y, w, h, fill=fill, line_color=WHITE, line_pt=1.2, rounded=True, radius=0.08)
        add_textbox(
            slide, x + 0.04, y + 0.02, w - 0.08, h - 0.04,
            text, font=FONT_SANS, size=fpt, color=tc, bold=True,
            align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.02,
        )

    # Footnote scribble mimicking SmartArt chaos
    add_textbox(
        slide, bx + 0.14, by + bh - 0.28, bw - 0.28, 0.22,
        "*Lines cross between divisions; dashed rules undefined.",
        font=FONT_SANS, size=6.8, color=SLATE, italic=True, align=PP_ALIGN.CENTER,
    )


def build_slide_2(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, CANVAS)

    add_header(
        slide,
        "02  ·  BEFORE & AFTER TRANSFORMATION",
        "From tangled SmartArt boxes to effortless reporting clarity",
    )

    # Left Panel: BEFORE · DEFAULT SMARTART
    lx, ly, lw, lh = 0.65, 1.38, 4.32, 5.40
    add_rect(slide, lx, ly, lw, lh, fill=WHITE, line_color=HAIRLINE, line_pt=0.85)
    add_rect(slide, lx, ly, lw, 0.045, fill=SLATE_LIGHT)

    add_textbox(
        slide, lx + 0.20, ly + 0.16, 3.0, 0.24,
        "BEFORE  ·  DEFAULT SMARTART",
        font=FONT_MONO, size=7.8, color=SLATE, bold=True, valign=MSO_ANCHOR.MIDDLE,
    )
    add_pill(
        slide, lx + lw - 0.92, ly + 0.16, 0.72, 0.22,
        "UNEDITED", fill=PANEL_ALT, text_color=SLATE, font_size=6.0, bold=True,
    )

    draw_bad_smartart(slide, lx + 0.18, ly + 0.54, lw - 0.36, 4.02)

    # 3 mono diagnosis tags at bottom of left panel
    add_textbox(
        slide, lx + 0.20, ly + 4.66, lw - 0.40, 0.20,
        "DIAGNOSIS", font=FONT_MONO, size=6.2, color=SLATE_LIGHT, bold=True,
    )
    tags = ["CLASHING FILLS", "UNEVEN BOXES", "UNCLEAR TIERS"]
    tx = lx + 0.20
    tag_ws = [1.26, 1.18, 1.24]
    for label, tw in zip(tags, tag_ws):
        add_pill(
            slide, tx, ly + 4.90, tw, 0.29,
            label, fill=CANVAS, text_color=SLATE,
            border_color=HAIRLINE, border_pt=0.75, font_size=6.5, bold=True,
        )
        tx += tw + 0.12

    # Transition chevron between panels
    chev = slide.shapes.add_shape(
        MSO_SHAPE.RIGHT_ARROW, Inches(5.06), Inches(3.96), Inches(0.25), Inches(0.24)
    )
    chev.fill.solid()
    chev.fill.fore_color.rgb = TEAL
    chev.line.fill.background()
    strip_shadow(chev)

    # Right Panel: AFTER · DESIGNER-STRUCTURED HIERARCHY
    rx, ry, rw, rh = 5.40, 1.38, 7.283, 5.40
    add_rect(slide, rx, ry, rw, rh, fill=WHITE, line_color=HAIRLINE, line_pt=0.85)
    add_rect(slide, rx, ry, rw, 0.045, fill=TEAL)

    add_textbox(
        slide, rx + 0.24, ry + 0.16, 4.6, 0.24,
        "AFTER  ·  DESIGNER-STRUCTURED HIERARCHY",
        font=FONT_MONO, size=7.8, color=TEAL, bold=True, valign=MSO_ANCHOR.MIDDLE,
    )
    add_pill(
        slide, rx + rw - 1.38, ry + 0.16, 1.14, 0.22,
        "3 TIERS · 420 FTE", fill=TEAL_TINT, text_color=TEAL, font_size=6.0, bold=True,
    )

    # Column geometry inside right panel
    pad_x = 0.24
    usable_w = rw - 2 * pad_x  # 6.803"
    col_gap = 0.25
    col_w = (usable_w - 2 * col_gap) / 3.0  # ~2.101"
    col_xs = [rx + pad_x + i * (col_w + col_gap) for i in range(3)]
    col_cxs = [x + col_w / 2.0 for x in col_xs]
    center_cx = col_cxs[1]  # Exact center of panel & middle column

    # TIER 1: CEO (Deep Charcoal #182026)
    t1_w, t1_h = 2.38, 0.84
    t1_x = center_cx - t1_w / 2.0
    t1_y = ry + 0.62
    add_rect(slide, t1_x, t1_y, t1_w, t1_h, fill=INK)
    add_textbox(
        slide, t1_x + 0.16, t1_y + 0.11, 1.1, 0.17,
        "TIER 01", font=FONT_MONO, size=6.2, color=SLATE_LIGHT, bold=True,
    )
    add_pill(
        slide, t1_x + t1_w - 0.78, t1_y + 0.09, 0.64, 0.20,
        "420 FTE", fill=INK_PILL, text_color=SOFT_TEXT, font_size=5.8, bold=True,
    )
    add_textbox(
        slide, t1_x + 0.16, t1_y + 0.29, t1_w - 0.32, 0.28,
        "CEO", font=FONT_SANS, size=14.0, color=WHITE, bold=True,
    )
    add_textbox(
        slide, t1_x + 0.16, t1_y + 0.56, t1_w - 0.32, 0.20,
        "Managing Partner / CEO", font=FONT_SANS, size=8.3, color=SOFT_TEXT,
    )

    # Dashed Amber Advisory Link -> External Audit Committee
    adv_x = t1_x + t1_w + 0.42
    adv_w = (rx + rw - pad_x) - adv_x  # cleanly aligned to right inner margin
    adv_h = 0.72
    adv_y = t1_y + (t1_h - adv_h) / 2.0
    add_line(
        slide, t1_x + t1_w, t1_y + t1_h / 2.0, adv_x, adv_y + adv_h / 2.0,
        color=AMBER, pt=1.5, dashed=True,
    )
    add_rect(
        slide, adv_x, adv_y, adv_w, adv_h,
        fill=AMBER_TINT, line_color=AMBER, line_pt=1.0, dashed=True,
    )
    add_textbox(
        slide, adv_x + 0.12, adv_y + 0.09, adv_w - 0.24, 0.16,
        "ADVISORY · DOTTED LINE", font=FONT_MONO, size=5.5, color=AMBER, bold=True,
    )
    add_textbox(
        slide, adv_x + 0.12, adv_y + 0.27, adv_w - 0.24, 0.24,
        "External Audit", font=FONT_SANS, size=9.2, color=INK, bold=True,
    )
    add_textbox(
        slide, adv_x + 0.12, adv_y + 0.46, adv_w - 0.24, 0.18,
        "Committee", font=FONT_SANS, size=8.5, color=SLATE,
    )

    # Orthogonal connector: Tier 1 -> horizontal rail -> Tier 2 cards
    t2_y = t1_y + t1_h + 0.54
    rail_y = t1_y + t1_h + 0.27
    add_vline_bar(slide, center_cx, t1_y + t1_h, rail_y - (t1_y + t1_h), 1.5, INK)
    add_hline_bar(slide, col_cxs[0], rail_y, col_cxs[2] - col_cxs[0], 1.5, INK)

    # TIER 2 & TIER 3 DATA
    divisions = [
        {
            "title": "General Counsel",
            "sub": "Legal & Compliance",
            "fte": "38 FTE",
            "teams": [
                ("Regulatory & Risk", "M. Alvarez · 18 FTE"),
                ("Contracts & IP", "D. Okafor · 20 FTE"),
            ],
        },
        {
            "title": "Chief Operating Officer",
            "sub": "Operations & Delivery",
            "fte": "195 FTE",
            "teams": [
                ("Client Delivery", "R. Patel · 118 FTE"),
                ("People & IT Ops", "S. Kim · 77 FTE"),
            ],
        },
        {
            "title": "Chief Financial Officer",
            "sub": "Finance & Treasury",
            "fte": "84 FTE",
            "teams": [
                ("FP&A & Reporting", "J. Brooks · 46 FTE"),
                ("Treasury & Tax", "L. Chen · 38 FTE"),
            ],
        },
    ]

    t2_h = 0.86
    t3_h = 0.64
    t3_gap = 0.18

    for i, div in enumerate(divisions):
        cx_col = col_xs[i]
        ccx = col_cxs[i]

        # Drop tick from rail to Tier 2 card
        add_vline_bar(slide, ccx, rail_y, t2_y - rail_y, 1.5, INK)

        # Tier 2 Teal Card
        add_rect(slide, cx_col, t2_y, col_w, t2_h, fill=TEAL)
        add_textbox(
            slide, cx_col + 0.13, t2_y + 0.10, 0.90, 0.16,
            "TIER 02", font=FONT_MONO, size=5.9, color=TEAL_SUB, bold=True,
        )
        add_pill(
            slide, cx_col + col_w - 0.74, t2_y + 0.08, 0.62, 0.19,
            div["fte"], fill=TEAL_DARK, text_color=WHITE, font_size=5.6, bold=True,
        )
        add_textbox(
            slide, cx_col + 0.13, t2_y + 0.30, col_w - 0.24, 0.28,
            div["title"], font=FONT_SANS, size=10.2, color=WHITE, bold=True,
        )
        add_textbox(
            slide, cx_col + 0.13, t2_y + 0.56, col_w - 0.24, 0.20,
            div["sub"], font=FONT_SANS, size=7.8, color=TEAL_SUB,
        )

        # Left-rail orthogonal spine to 2 Tier 3 cards
        spine_x = cx_col + 0.14
        t3_x = cx_col + 0.29
        t3_w = col_w - 0.29
        t3_y1 = t2_y + t2_h + 0.30
        t3_y2 = t3_y1 + t3_h + t3_gap

        add_vline_bar(
            slide, spine_x, t2_y + t2_h,
            (t3_y2 + t3_h / 2.0) - (t2_y + t2_h), 1.35, INK,
        )

        for (team_name, team_meta), ty in zip(div["teams"], (t3_y1, t3_y2)):
            add_hline_bar(slide, spine_x, ty + t3_h / 2.0, t3_x - spine_x, 1.35, INK)
            add_rect(slide, t3_x, ty, t3_w, t3_h, fill=WHITE, line_color=HAIRLINE, line_pt=0.8)
            add_rect(slide, t3_x, ty, 0.055, t3_h, fill=TEAL)
            add_textbox(
                slide, t3_x + 0.14, ty + 0.12, t3_w - 0.22, 0.23,
                team_name, font=FONT_SANS, size=9.1, color=INK, bold=True,
            )
            add_textbox(
                slide, t3_x + 0.14, ty + 0.36, t3_w - 0.22, 0.18,
                team_meta, font=FONT_MONO, size=6.2, color=SLATE,
            )

    # Bottom clean legend strip inside After panel
    leg_y = ry + rh - 0.44
    add_rect(slide, rx + pad_x, leg_y - 0.10, usable_w, 0.01, fill=HAIRLINE)

    add_hline_bar(slide, rx + pad_x, leg_y + 0.10, 0.34, 1.5, INK)
    add_textbox(
        slide, rx + pad_x + 0.42, leg_y + 0.00, 1.15, 0.20,
        "Direct Report", font=FONT_SANS, size=7.6, color=SLATE, valign=MSO_ANCHOR.MIDDLE,
    )

    add_line(slide, rx + pad_x + 1.68, leg_y + 0.10, rx + pad_x + 2.02, leg_y + 0.10, color=AMBER, pt=1.5, dashed=True)
    add_textbox(
        slide, rx + pad_x + 2.10, leg_y + 0.00, 1.60, 0.20,
        "Advisory / Dotted-Line", font=FONT_SANS, size=7.6, color=AMBER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Compact tier swatches on right
    sw_x = rx + rw - pad_x - 2.68
    for swatch_fill, border, lbl in [
        (INK, None, "T1 Exec"),
        (TEAL, None, "T2 Lead"),
        (WHITE, HAIRLINE, "T3 Team"),
    ]:
        add_rect(slide, sw_x, leg_y + 0.04, 0.14, 0.12, fill=swatch_fill, line_color=border, line_pt=0.75)
        add_textbox(
            slide, sw_x + 0.19, leg_y + 0.00, 0.68, 0.20,
            lbl, font=FONT_MONO, size=6.2, color=SLATE, valign=MSO_ANCHOR.MIDDLE,
        )
        sw_x += 0.90

    add_footer(slide, "02 / 03")


def add_callout_leader(slide, ax, ay, tx, ty, side="right"):
    """Draw a crisp flat hairline callout leader from anchor dot to label."""
    add_oval(slide, ax - 0.038, ay - 0.038, 0.076, 0.076, fill=TEAL)
    add_hline_bar(slide, min(ax, tx), ay, abs(tx - ax), 0.9, SLATE_LIGHT)
    if abs(ty - ay) > 0.005:
        add_vline_bar(slide, tx, min(ay, ty), abs(ty - ay), 0.9, SLATE_LIGHT)


def build_slide_3(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, CANVAS)

    add_header(
        slide,
        "03  ·  THE DESIGNER'S ORG CHART SYSTEM",
        "Four structural rules that keep complex org charts readable",
    )

    # Left 60%: Anatomy Diagram Panel
    ax, ay, aw, ah = 0.65, 1.38, 7.12, 5.40
    add_rect(slide, ax, ay, aw, ah, fill=WHITE, line_color=HAIRLINE, line_pt=0.85)
    add_rect(slide, ax, ay, aw, 0.045, fill=INK)

    add_textbox(
        slide, ax + 0.28, ay + 0.18, 4.2, 0.22,
        "CARD & CONNECTOR ANATOMY",
        font=FONT_MONO, size=7.8, color=INK, bold=True, valign=MSO_ANCHOR.MIDDLE,
    )
    add_pill(
        slide, ax + aw - 1.34, ay + 0.16, 1.06, 0.24,
        "SPEC · v1.0", fill=CANVAS, text_color=SLATE,
        border_color=HAIRLINE, border_pt=0.65, font_size=6.2, bold=True,
    )

    # Specimen Card (centered cleanly with callout room left & right)
    cx, cy, cw, ch = ax + 2.02, ay + 0.56, 2.74, 1.24
    add_rect(slide, cx, cy, cw, ch, fill=WHITE, line_color=HAIRLINE, line_pt=1.0)
    add_rect(slide, cx, cy, 0.11, ch, fill=TEAL)  # Tier Accent Bar

    add_textbox(
        slide, cx + 0.24, cy + 0.16, cw - 0.36, 0.30,
        "VP, Client Delivery", font=FONT_SANS, size=14.2, color=INK, bold=True,
    )
    add_textbox(
        slide, cx + 0.24, cy + 0.49, cw - 0.36, 0.24,
        "Rachel Patel", font=FONT_SANS, size=10.8, color=SLATE,
    )
    add_pill(
        slide, cx + 0.24, cy + 0.84, 0.90, 0.24,
        "118 FTE", fill=TEAL_TINT, text_color=TEAL, font_size=6.8, bold=True,
    )

    # Left callout: Tier Accent Bar
    add_callout_leader(slide, cx + 0.055, cy + 0.62, ax + 1.56, cy + 0.62)
    add_textbox(
        slide, ax + 0.26, cy + 0.44, 1.24, 0.20,
        "TIER ACCENT BAR", font=FONT_MONO, size=6.6, color=TEAL,
        bold=True, align=PP_ALIGN.RIGHT,
    )
    add_textbox(
        slide, ax + 0.26, cy + 0.63, 1.24, 0.20,
        "0.11\" level indicator", font=FONT_SANS, size=7.6, color=SLATE,
        align=PP_ALIGN.RIGHT,
    )

    # Right callouts (stepped gently vertically so labels have generous breathing room)
    r_label_x = cx + cw + 0.46
    # Callout 1: Bold Role Title (angled up slightly via clean elbow)
    add_callout_leader(slide, cx + cw - 0.34, cy + 0.30, r_label_x - 0.08, cy + 0.16)
    add_textbox(
        slide, r_label_x, cy - 0.02, 1.78, 0.19,
        "BOLD TITLE", font=FONT_MONO, size=6.5, color=INK, bold=True,
    )
    add_textbox(
        slide, r_label_x, cy + 0.16, 1.78, 0.17,
        "Noto Sans Bold · role", font=FONT_SANS, size=7.4, color=SLATE,
    )

    # Callout 2: Regular Name (straight horizontal)
    add_callout_leader(slide, cx + cw - 0.72, cy + 0.62, r_label_x - 0.08, cy + 0.62)
    add_textbox(
        slide, r_label_x, cy + 0.45, 1.78, 0.19,
        "REGULAR NAME", font=FONT_MONO, size=6.5, color=INK, bold=True,
    )
    add_textbox(
        slide, r_label_x, cy + 0.63, 1.78, 0.17,
        "Noto Sans Regular · #52606D", font=FONT_SANS, size=7.2, color=SLATE,
    )

    # Callout 3: Mono Headcount Pill (elbow down slightly)
    add_callout_leader(slide, cx + 1.14, cy + 0.96, r_label_x - 0.08, cy + 1.08)
    add_textbox(
        slide, r_label_x, cy + 0.91, 1.78, 0.19,
        "MONO HEADCOUNT PILL", font=FONT_MONO, size=6.5, color=TEAL, bold=True,
    )
    add_textbox(
        slide, r_label_x, cy + 1.09, 1.78, 0.17,
        "JetBrainsMono · fixed width", font=FONT_SANS, size=7.4, color=SLATE,
    )

    # Small dimension caption under specimen card
    add_textbox(
        slide, cx, cy + ch + 0.10, cw, 0.18,
        "FIXED PEER PROPORTIONS  ·  2.2 : 1 ASPECT RATIO",
        font=FONT_MONO, size=5.9, color=SLATE_LIGHT, align=PP_ALIGN.CENTER,
    )

    # Divider 1
    div1_y = ay + 2.22
    add_rect(slide, ax + 0.28, div1_y, aw - 0.56, 0.012, fill=HAIRLINE)

    # Section 2: Connector Semantics
    add_textbox(
        slide, ax + 0.28, div1_y + 0.16, 4.0, 0.20,
        "CONNECTOR SEMANTICS", font=FONT_MONO, size=7.4, color=SLATE, bold=True,
    )

    cbox_y = div1_y + 0.44
    cbox_w = (aw - 0.56 - 0.26) / 2.0  # ~3.15"
    cbox_h = 0.88

    # Solid 1.5pt Charcoal -> Direct Report
    add_rect(slide, ax + 0.28, cbox_y, cbox_w, cbox_h, fill=CANVAS, line_color=HAIRLINE, line_pt=0.7)
    add_oval(slide, ax + 0.52, cbox_y + 0.30, 0.09, 0.09, fill=INK)
    add_hline_bar(slide, ax + 0.565, cbox_y + 0.345, 0.86, 1.5, INK)
    add_oval(slide, ax + 1.40, cbox_y + 0.30, 0.09, 0.09, fill=INK)
    add_textbox(
        slide, ax + 1.66, cbox_y + 0.17, cbox_w - 1.50, 0.24,
        "Direct Report", font=FONT_SANS, size=9.8, color=INK, bold=True,
    )
    add_textbox(
        slide, ax + 1.66, cbox_y + 0.41, cbox_w - 1.50, 0.34,
        "Solid 1.5pt Charcoal\nFormal line authority",
        font=FONT_MONO, size=6.1, color=SLATE, line_spacing=1.25,
    )

    # Dashed 1.5pt Amber -> Dotted-Line / Advisory
    rbox_x = ax + 0.28 + cbox_w + 0.26
    add_rect(slide, rbox_x, cbox_y, cbox_w, cbox_h, fill=AMBER_TINT, line_color=HAIRLINE, line_pt=0.7)
    add_oval(slide, rbox_x + 0.24, cbox_y + 0.30, 0.09, 0.09, fill=AMBER)
    add_line(slide, rbox_x + 0.31, cbox_y + 0.345, rbox_x + 1.15, cbox_y + 0.345, color=AMBER, pt=1.5, dashed=True)
    add_oval(slide, rbox_x + 1.12, cbox_y + 0.30, 0.09, 0.09, fill=AMBER)
    add_textbox(
        slide, rbox_x + 1.38, cbox_y + 0.17, cbox_w - 1.48, 0.24,
        "Dotted-Line / Advisory", font=FONT_SANS, size=9.8, color=AMBER, bold=True,
    )
    add_textbox(
        slide, rbox_x + 1.38, cbox_y + 0.41, cbox_w - 1.48, 0.34,
        "Dashed 1.5pt Amber\nMatrix or board oversight",
        font=FONT_MONO, size=6.1, color=SLATE, line_spacing=1.25,
    )

    # Divider 2
    div2_y = cbox_y + cbox_h + 0.22
    add_rect(slide, ax + 0.28, div2_y, aw - 0.56, 0.012, fill=HAIRLINE)

    # Section 3: Color-by-Tier Legend
    add_textbox(
        slide, ax + 0.28, div2_y + 0.16, 4.0, 0.20,
        "COLOR-BY-TIER LEGEND", font=FONT_MONO, size=7.4, color=SLATE, bold=True,
    )

    lcard_y = div2_y + 0.44
    lcard_w = (aw - 0.56 - 2 * 0.22) / 3.0  # ~2.04"
    lcard_h = 0.94
    tiers = [
        ("TIER 01", "Executive", "CEO / Managing Partner", INK, WHITE, SOFT_TEXT, "#182026", None),
        ("TIER 02", "Division Lead", "C-Suite / Functional Head", TEAL, WHITE, TEAL_SUB, "#0F6D6E", None),
        ("TIER 03", "Practice Lead", "Team / Regional Lead", WHITE, INK, SLATE, "#FFFFFF", HAIRLINE),
    ]
    for i, (tag, role, desc, fill_c, tc, sub_c, hex_code, border_c) in enumerate(tiers):
        lx_i = ax + 0.28 + i * (lcard_w + 0.22)
        add_rect(slide, lx_i, lcard_y, lcard_w, lcard_h, fill=fill_c, line_color=border_c, line_pt=0.85)
        if i == 2:
            add_rect(slide, lx_i, lcard_y, 0.06, lcard_h, fill=TEAL)
        add_textbox(
            slide, lx_i + 0.16, lcard_y + 0.14, 0.86, 0.16,
            tag, font=FONT_MONO, size=5.9, color=sub_c, bold=True,
        )
        add_textbox(
            slide, lx_i + lcard_w - 0.80, lcard_y + 0.14, 0.66, 0.16,
            hex_code, font=FONT_MONO, size=5.6, color=sub_c, align=PP_ALIGN.RIGHT,
        )
        add_textbox(
            slide, lx_i + 0.16, lcard_y + 0.36, lcard_w - 0.28, 0.26,
            role, font=FONT_SANS, size=11.0, color=tc, bold=True,
        )
        add_textbox(
            slide, lx_i + 0.16, lcard_y + 0.64, lcard_w - 0.28, 0.20,
            desc, font=FONT_SANS, size=7.5, color=sub_c,
        )

    # Right 40%: 4 Crisp Numbered Design Rules
    rx, ry, rw = 8.05, 1.38, 4.633
    rules = [
        (
            "01",
            "Color Encodes Tier,\nNot Department",
            "Assign fills strictly to reporting level so executives read hierarchy instantly. Reserve amber for advisory links.",
        ),
        (
            "02",
            "Strict 90° Orthogonal\nConnectors",
            "Route every reporting line along horizontal and vertical rails. Eliminate diagonal lines, curves, and crossings.",
        ),
        (
            "03",
            "Fixed Card Geometry &\nType Hierarchy",
            "Lock card width, height, padding, and font roles across peers so box size never implies unintended seniority.",
        ),
        (
            "04",
            "Cap Depth at 3 Tiers\nPer Slide",
            "Present one uncluttered overview, then break deeper teams onto follow-on slides to preserve boardroom legibility.",
        ),
    ]

    rule_h = 1.215
    rule_gap = 0.18
    for i, (num, title, body) in enumerate(rules):
        ry_i = ry + i * (rule_h + rule_gap)
        add_rect(slide, rx, ry_i, rw, rule_h, fill=WHITE, line_color=HAIRLINE, line_pt=0.85)
        add_rect(slide, rx, ry_i, 0.065, rule_h, fill=TEAL)

        # Number badge
        add_rect(slide, rx + 0.22, ry_i + 0.20, 0.46, 0.34, fill=TEAL_TINT, rounded=True, radius=0.14)
        add_textbox(
            slide, rx + 0.22, ry_i + 0.20, 0.46, 0.34,
            num, font=FONT_MONO, size=10.5, color=TEAL, bold=True,
            align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )

        add_textbox(
            slide, rx + 0.82, ry_i + 0.14, rw - 1.02, 0.46,
            title, font=FONT_SANS, size=11.6, color=INK, bold=True, line_spacing=1.08,
        )
        add_textbox(
            slide, rx + 0.82, ry_i + 0.62, rw - 1.02, 0.48,
            body, font=FONT_SANS, size=8.4, color=SLATE, line_spacing=1.28,
        )

    add_footer(slide, "03 / 03")


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)

    build_slide_1(prs)
    build_slide_2(prs)
    build_slide_3(prs)

    prs.save(str(OUT_PPTX))
    print(f"Saved: {OUT_PPTX}")


if __name__ == "__main__":
    main()
