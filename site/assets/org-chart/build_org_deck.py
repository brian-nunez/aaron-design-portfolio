#!/usr/bin/env python3
"""Build a 3-slide 16:9 official Corporate Entity & Ownership Structure Chart."""

from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

OUT_DIR = Path("/home/brian/workspace/aaron/site/assets/org-chart")
OUT_PPTX = OUT_DIR / "org-chart.pptx"

# Slide dimensions (16:9 widescreen)
SW = 13.333
SH = 7.5

# Installed Linux fonts
FONT_SANS = "Liberation Sans"
FONT_MONO = "JetBrainsMono NF"

# Official Legal / Corporate Structure Palette
WHITE = RGBColor(0xFF, 0xFF, 0xFF)          # #FFFFFF
CANVAS = RGBColor(0xF7, 0xF8, 0xFA)         # #F7F8FA
PANEL_BG = RGBColor(0xF1, 0xF4, 0xF8)       # #F1F4F8

INK = RGBColor(0x1A, 0x20, 0x2C)            # #1A202C
MUTED = RGBColor(0x4A, 0x55, 0x68)          # #4A5568
MUTED_LIGHT = RGBColor(0x71, 0x80, 0x96)    # #718096
LINE_DARK = RGBColor(0x2D, 0x37, 0x48)      # #2D3748
RULE = RGBColor(0xCB, 0xD5, 0xE0)           # #CBD5E0
RULE_LIGHT = RGBColor(0xE2, 0xE8, 0xF0)     # #E2E8F0

# Standard Entity Type Colors
NAVY = RGBColor(0x1E, 0x2D, 0x40)           # Corporation
NAVY_SOFT = RGBColor(0xEC, 0xF0, 0xF5)
NAVY_BORDER = RGBColor(0x1E, 0x2D, 0x40)
NAVY_SUB = RGBColor(0xCB, 0xD5, 0xE0)

TEAL = RGBColor(0x2C, 0x5F, 0x6E)           # LLC
TEAL_SOFT = RGBColor(0xEB, 0xF3, 0xF5)
TEAL_TEXT_LIGHT = RGBColor(0xD3, 0xE6, 0xEC)

BRONZE = RGBColor(0x7A, 0x54, 0x2E)         # Limited Partnership (LP)
BRONZE_DARK = RGBColor(0x5C, 0x3E, 0x20)
BRONZE_SOFT = RGBColor(0xF7, 0xF1, 0xEA)
BRONZE_LIGHT = RGBColor(0xF1, 0xE3, 0xD3)

PLUM = RGBColor(0x6B, 0x2D, 0x46)           # Joint Venture / Trust (JV)
PLUM_DARK = RGBColor(0x4E, 0x1E, 0x32)
PLUM_SOFT = RGBColor(0xF6, 0xEC, 0xF0)
PLUM_LIGHT = RGBColor(0xEE, 0xD7, 0xE0)

# Faint decorative line for cover motif
MOTIF_LINE = RGBColor(0xD8, 0xE0, 0xE9)
MOTIF_FILL = RGBColor(0xEF, 0xF2, 0xF6)


def strip_shadow(shape):
    """Ensure zero drop shadows, glows, or theme effectRefs on any shape."""
    shape.shadow.inherit = False
    el = shape._element
    style = el.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    sp_pr = el.find(qn("p:spPr"))
    if sp_pr is not None:
        for tag in ("a:effectLst", "a:effectDag"):
            old = sp_pr.find(qn(tag))
            if old is not None:
                sp_pr.remove(old)
        etree.SubElement(sp_pr, qn("a:effectLst"))


def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill=None, line_color=None, line_pt=0.0):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line_color is not None and line_pt > 0:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    strip_shadow(shp)
    return shp


def add_rounded(slide, x, y, w, h, fill=None, line_color=None, line_pt=0.0, radius=0.18):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    try:
        shp.adjustments[0] = radius
    except Exception:
        pass
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line_color is not None and line_pt > 0:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    strip_shadow(shp)
    return shp


def add_pill(slide, x, y, w, h, fill=None, line_color=None, line_pt=0.0):
    """Pill / stadium shape for LLC entities and ownership percentage tags."""
    return add_rounded(slide, x, y, w, h, fill=fill, line_color=line_color, line_pt=line_pt, radius=0.5)


def add_triangle(slide, x, y, w, h, fill=None, line_color=None, line_pt=0.0):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line_color is not None and line_pt > 0:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    strip_shadow(shp)
    return shp


def add_hexagon(slide, x, y, w, h, fill=None, line_color=None, line_pt=0.0, adj=0.14):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.HEXAGON, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    try:
        shp.adjustments[0] = adj
    except Exception:
        pass
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line_color is not None and line_pt > 0:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    strip_shadow(shp)
    return shp


def add_line(slide, x1, y1, x2, y2, color=LINE_DARK, pt=1.4, dash=None):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    conn.line.color.rgb = color
    conn.line.width = Pt(pt)
    if dash:
        ln = conn._element.find(f".//{qn('a:ln')}")
        if ln is not None:
            prst = etree.SubElement(ln, qn("a:prstDash"))
            prst.set("val", dash)
    strip_shadow(conn)
    return conn


def set_text_runs(tf, paragraphs, anchor=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.04, 0.02, 0.02)):
    """Configure a text frame with structured paragraphs and zero extra spacing."""
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    for i, pdata in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = pdata.get("align", PP_ALIGN.CENTER)
        p.space_before = Pt(pdata.get("space_before", 0))
        p.space_after = Pt(pdata.get("space_after", 0))
        if "line_spacing" in pdata:
            p.line_spacing = pdata["line_spacing"]
        for run_spec in pdata["runs"]:
            r = p.add_run()
            r.text = run_spec["text"]
            r.font.name = run_spec.get("font", FONT_SANS)
            r.font.size = Pt(run_spec.get("size", 10))
            r.font.bold = run_spec.get("bold", False)
            r.font.italic = run_spec.get("italic", False)
            r.font.color.rgb = run_spec.get("color", INK)


def add_textbox(slide, x, y, w, h, paragraphs, anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0)):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    set_text_runs(tb.text_frame, paragraphs, anchor=anchor, margins=margins)
    strip_shadow(tb)
    return tb


def add_ownership_pill(slide, cx, cy, label, w=0.58, h=0.23, border=LINE_DARK, text_color=INK):
    """Crisp white pill centered on (cx, cy) displaying exact ownership %."""
    shp = add_pill(
        slide, cx - w / 2, cy - h / 2, w, h, fill=WHITE, line_color=border, line_pt=1.0
    )
    set_text_runs(
        shp.text_frame,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": label,
                        "font": FONT_MONO,
                        "size": 7.5,
                        "bold": True,
                        "color": text_color,
                    }
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.02, 0.02, 0.0, 0.0),
    )
    return shp


def set_cell_border(cell, side, color_hex="CBD5E0", width_emu=6350):
    """Apply clean thin border to a single table cell edge."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tag = f"a:ln{side}"
    old = tcPr.find(qn(tag))
    if old is not None:
        tcPr.remove(old)
    ln = etree.SubElement(tcPr, qn(tag))
    ln.set("w", str(width_emu))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    solidFill = etree.SubElement(ln, qn("a:solidFill"))
    srgbClr = etree.SubElement(solidFill, qn("a:srgbClr"))
    srgbClr.set("val", color_hex)


def clear_cell_side_borders(cell, sides=("L", "R", "T")):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for side in sides:
        tag = f"a:ln{side}"
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(tag))
        ln.set("w", "0")
        etree.SubElement(ln, qn("a:noFill"))


def add_footer(slide, page_num, total=3):
    add_line(slide, 0.50, 7.14, SW - 0.50, 7.14, color=RULE_LIGHT, pt=0.75)
    add_textbox(
        slide,
        0.50,
        7.19,
        8.5,
        0.22,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "ALDERWOOD GLOBAL HOLDINGS, INC.  ·  ILLUSTRATIVE CORPORATE STRUCTURE CHART  ·  Q4 2026",
                        "font": FONT_MONO,
                        "size": 6.5,
                        "color": MUTED_LIGHT,
                    }
                ],
            }
        ],
    )
    add_textbox(
        slide,
        SW - 1.50,
        7.19,
        1.00,
        0.22,
        [
            {
                "align": PP_ALIGN.RIGHT,
                "runs": [
                    {
                        "text": f"{page_num} / {total}",
                        "font": FONT_MONO,
                        "size": 6.5,
                        "bold": True,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )


# ---------------------------------------------------------------------------
# SLIDE 1 — Cover & Entity Structure Summary
# ---------------------------------------------------------------------------
def build_slide_1(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, CANVAS)

    # Full-height Deep Navy left architectural bar
    add_rect(slide, 0.0, 0.0, 0.16, SH, fill=NAVY)
    # Subtle top hairline
    add_rect(slide, 0.16, 0.0, SW - 0.16, 0.05, fill=TEAL)

    # Subtle architectural mini-chart watermark motif on the right side
    mx = 9.15
    add_line(slide, mx + 1.65, 1.55, mx + 1.65, 2.15, color=MOTIF_LINE, pt=1.1)
    add_line(slide, mx + 0.50, 2.15, mx + 2.80, 2.15, color=MOTIF_LINE, pt=1.1)
    add_line(slide, mx + 0.50, 2.15, mx + 0.50, 2.55, color=MOTIF_LINE, pt=1.1)
    add_line(slide, mx + 1.65, 2.15, mx + 1.65, 2.55, color=MOTIF_LINE, pt=1.1)
    add_line(slide, mx + 2.80, 2.15, mx + 2.80, 2.55, color=MOTIF_LINE, pt=1.1)

    # Motif row 1 (Rect)
    add_rect(slide, mx + 0.85, 1.00, 1.60, 0.55, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.2)
    # Motif row 2 (Rect, Triangle, Rect)
    add_rect(slide, mx + 0.00, 2.55, 1.00, 0.45, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.1)
    add_triangle(slide, mx + 1.15, 2.50, 1.00, 0.62, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.1)
    add_rect(slide, mx + 2.30, 2.55, 1.00, 0.45, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.1)

    # Motif spines & row 3 shapes (Pill, Hex, Rect)
    add_line(slide, mx + 0.16, 3.00, mx + 0.16, 4.10, color=MOTIF_LINE, pt=1.0)
    add_line(slide, mx + 0.16, 3.45, mx + 0.34, 3.45, color=MOTIF_LINE, pt=1.0)
    add_line(slide, mx + 0.16, 4.10, mx + 0.34, 4.10, color=MOTIF_LINE, pt=1.0)
    add_pill(slide, mx + 0.34, 3.25, 0.72, 0.40, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.0)
    add_pill(slide, mx + 0.34, 3.90, 0.72, 0.40, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.0)

    add_line(slide, mx + 1.32, 3.12, mx + 1.32, 4.10, color=MOTIF_LINE, pt=1.0)
    add_line(slide, mx + 1.32, 3.45, mx + 1.48, 3.45, color=MOTIF_LINE, pt=1.0)
    add_line(slide, mx + 1.32, 4.10, mx + 1.48, 4.10, color=MOTIF_LINE, pt=1.0)
    add_hexagon(slide, mx + 1.48, 3.25, 0.72, 0.40, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.0)
    add_pill(slide, mx + 1.48, 3.90, 0.72, 0.40, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.0)

    add_line(slide, mx + 2.46, 3.00, mx + 2.46, 4.10, color=MOTIF_LINE, pt=1.0)
    add_line(slide, mx + 2.46, 3.45, mx + 2.62, 3.45, color=MOTIF_LINE, pt=1.0)
    add_line(slide, mx + 2.46, 4.10, mx + 2.62, 4.10, color=MOTIF_LINE, pt=1.0)
    add_rect(slide, mx + 2.62, 3.25, 0.72, 0.40, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.0)
    add_pill(slide, mx + 2.62, 3.90, 0.72, 0.40, fill=MOTIF_FILL, line_color=MOTIF_LINE, line_pt=1.0)

    # Tiny motif label
    add_textbox(
        slide,
        mx + 0.00,
        4.48,
        3.35,
        0.25,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "SCHEMATIC  ·  CORP  ·  LLC  ·  LP  ·  JV",
                        "font": FONT_MONO,
                        "size": 6.5,
                        "color": MUTED_LIGHT,
                    }
                ],
            }
        ],
    )

    # Cover eyebrow
    add_textbox(
        slide,
        0.85,
        1.15,
        7.8,
        0.30,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "ALDERWOOD GLOBAL HOLDINGS, INC. · CORPORATE STRUCTURE",
                        "font": FONT_MONO,
                        "size": 9.5,
                        "bold": True,
                        "color": TEAL,
                    }
                ],
            }
        ],
    )

    # Main Title
    add_textbox(
        slide,
        0.85,
        1.62,
        7.8,
        1.65,
        [
            {
                "align": PP_ALIGN.LEFT,
                "line_spacing": 1.08,
                "runs": [
                    {
                        "text": "Global Legal Entity &\nOwnership Structure Chart",
                        "font": FONT_SANS,
                        "size": 38,
                        "bold": True,
                        "color": INK,
                    }
                ],
            }
        ],
    )

    # Accent bar below title
    add_rect(slide, 0.85, 3.38, 1.35, 0.055, fill=NAVY)
    add_rect(slide, 2.26, 3.38, 0.42, 0.055, fill=BRONZE)

    # Subtitle
    add_textbox(
        slide,
        0.85,
        3.68,
        7.45,
        0.95,
        [
            {
                "align": PP_ALIGN.LEFT,
                "line_spacing": 1.35,
                "runs": [
                    {
                        "text": "Official pre-closing corporate ownership diagram across parent, regional holding companies, operating LLCs, limited partnerships, and joint ventures.",
                        "font": FONT_SANS,
                        "size": 14.5,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )

    # Metadata stamp
    add_textbox(
        slide,
        0.85,
        4.68,
        7.4,
        0.28,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "PRE-CLOSING BINDER   ·   AS OF Q4 2026   ·   EXHIBIT A",
                        "font": FONT_MONO,
                        "size": 8.0,
                        "color": MUTED_LIGHT,
                    }
                ],
            }
        ],
    )

    # Bottom 3-Metric Strip (inside crisp white card)
    strip_x = 0.85
    strip_y = 5.45
    strip_w = SW - 1.70
    strip_h = 1.28
    add_rect(slide, strip_x, strip_y, strip_w, strip_h, fill=WHITE, line_color=RULE, line_pt=1.0)
    add_rect(slide, strip_x, strip_y, strip_w, 0.045, fill=NAVY)

    metrics = [
        ("11 Entities", "Parent, Holdings & Ops", NAVY),
        ("4 Entity Types", "Corp · LLC · LP · JV", TEAL),
        ("3 Jurisdictions", "US (DE) · UK · Germany", BRONZE),
    ]
    col_w = strip_w / 3
    for i, (value, caption, accent) in enumerate(metrics):
        cx = strip_x + i * col_w
        if i > 0:
            add_line(slide, cx, strip_y + 0.24, cx, strip_y + strip_h - 0.22, color=RULE_LIGHT, pt=1.0)
        add_rect(slide, cx + 0.42, strip_y + 0.30, 0.055, 0.68, fill=accent)
        add_textbox(
            slide,
            cx + 0.62,
            strip_y + 0.26,
            col_w - 0.85,
            0.46,
            [
                {
                    "align": PP_ALIGN.LEFT,
                    "runs": [
                        {
                            "text": value,
                            "font": FONT_SANS,
                            "size": 22,
                            "bold": True,
                            "color": INK,
                        }
                    ],
                }
            ],
        )
        add_textbox(
            slide,
            cx + 0.62,
            strip_y + 0.74,
            col_w - 0.85,
            0.30,
            [
                {
                    "align": PP_ALIGN.LEFT,
                    "runs": [
                        {
                            "text": caption,
                            "font": FONT_MONO,
                            "size": 9.0,
                            "color": MUTED,
                        }
                    ],
                }
            ],
        )

    add_footer(slide, 1, 3)


# ---------------------------------------------------------------------------
# SLIDE 2 — Official Corporate Entity & Ownership Structure Chart (Hero)
# ---------------------------------------------------------------------------
def add_corp_box(slide, x, y, w, h, name, subtitle, is_parent=False):
    if is_parent:
        shp = add_rect(slide, x, y, w, h, fill=NAVY, line_color=NAVY, line_pt=1.5)
        name_color = WHITE
        sub_color = NAVY_SUB
        name_size = 11.5
        sub_size = 7.0
    else:
        shp = add_rect(slide, x, y, w, h, fill=WHITE, line_color=NAVY, line_pt=1.6)
        # Subtle navy top band tucked cleanly inside the corporation box border
        add_rect(slide, x + 0.012, y + 0.012, w - 0.024, 0.055, fill=NAVY)
        name_color = INK
        sub_color = MUTED
        name_size = 9.5
        sub_size = 6.5

    set_text_runs(
        shp.text_frame,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 3,
                "runs": [
                    {
                        "text": name,
                        "font": FONT_SANS,
                        "size": name_size,
                        "bold": True,
                        "color": name_color,
                    }
                ],
            },
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": subtitle,
                        "font": FONT_MONO,
                        "size": sub_size,
                        "bold": False,
                        "color": sub_color,
                    }
                ],
            },
        ],
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.08, 0.08, 0.06, 0.04),
    )
    return shp


def add_llc_pill(slide, x, y, w, h, name, subtitle):
    shp = add_pill(slide, x, y, w, h, fill=TEAL_SOFT, line_color=TEAL, line_pt=1.6)
    set_text_runs(
        shp.text_frame,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 2,
                "runs": [
                    {
                        "text": name,
                        "font": FONT_SANS,
                        "size": 9.0,
                        "bold": True,
                        "color": INK,
                    }
                ],
            },
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": subtitle,
                        "font": FONT_MONO,
                        "size": 6.5,
                        "color": TEAL,
                    }
                ],
            },
        ],
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.14, 0.14, 0.03, 0.03),
    )
    return shp


def add_lp_triangle(slide, x, y, w, h, line1, line2, subtitle):
    shp = add_triangle(slide, x, y, w, h, fill=BRONZE, line_color=BRONZE_DARK, line_pt=1.5)
    # Place text in a separate transparent textbox anchored neatly inside the wide lower base.
    # Use separate paragraphs (never embedded '\n') so LibreOffice centers every line accurately.
    tb_w = w * 0.62
    tb_h = h * 0.50
    tb_x = x + (w - tb_w) / 2
    tb_y = y + h - tb_h - 0.07
    add_textbox(
        slide,
        tb_x,
        tb_y,
        tb_w,
        tb_h,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 0,
                "line_spacing": 1.05,
                "runs": [
                    {
                        "text": line1,
                        "font": FONT_SANS,
                        "size": 8.8,
                        "bold": True,
                        "color": WHITE,
                    }
                ],
            },
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 2,
                "line_spacing": 1.05,
                "runs": [
                    {
                        "text": line2,
                        "font": FONT_SANS,
                        "size": 8.8,
                        "bold": True,
                        "color": WHITE,
                    }
                ],
            },
            {
                "align": PP_ALIGN.CENTER,
                "space_before": 1,
                "runs": [
                    {
                        "text": subtitle,
                        "font": FONT_MONO,
                        "size": 6.1,
                        "color": BRONZE_LIGHT,
                    }
                ],
            },
        ],
        anchor=MSO_ANCHOR.BOTTOM,
        margins=(0.0, 0.0, 0.0, 0.01),
    )
    return shp


def add_jv_hexagon(slide, x, y, w, h, name, subtitle):
    shp = add_hexagon(slide, x, y, w, h, fill=PLUM, line_color=PLUM_DARK, line_pt=1.5, adj=0.14)
    set_text_runs(
        shp.text_frame,
        [
            {
                "align": PP_ALIGN.CENTER,
                "space_after": 2,
                "runs": [
                    {
                        "text": name,
                        "font": FONT_SANS,
                        "size": 9.0,
                        "bold": True,
                        "color": WHITE,
                    }
                ],
            },
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": subtitle,
                        "font": FONT_MONO,
                        "size": 6.3,
                        "color": PLUM_LIGHT,
                    }
                ],
            },
        ],
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.24, 0.24, 0.04, 0.04),
    )
    return shp


def build_slide_2(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)

    # Top official navy stripe
    add_rect(slide, 0.0, 0.0, SW, 0.07, fill=NAVY)

    # Header text
    add_textbox(
        slide,
        0.50,
        0.20,
        10.0,
        0.30,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "ALDERWOOD GLOBAL HOLDINGS, INC. — GLOBAL ENTITY STRUCTURE (AS OF Q4 2026)",
                        "font": FONT_SANS,
                        "size": 11.5,
                        "bold": True,
                        "color": INK,
                    }
                ],
            }
        ],
    )
    add_textbox(
        slide,
        0.50,
        0.47,
        9.8,
        0.24,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "Direct equity ownership tiers across parent, holding companies, operating LLCs, LP, and joint venture",
                        "font": FONT_SANS,
                        "size": 8.5,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )

    # Top-right status pill
    badge = add_rect(slide, SW - 2.48, 0.22, 1.98, 0.36, fill=CANVAS, line_color=RULE, line_pt=0.9)
    set_text_runs(
        badge.text_frame,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "PRE-CLOSING · Q4 2026",
                        "font": FONT_MONO,
                        "size": 7.0,
                        "bold": True,
                        "color": NAVY,
                    }
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    add_line(slide, 0.50, 0.78, SW - 0.50, 0.78, color=RULE, pt=0.9)

    # Subtle framing canvas behind the chart diagram area
    add_rect(slide, 0.50, 0.90, SW - 1.00, 5.44, fill=CANVAS, line_color=RULE_LIGHT, line_pt=0.8)

    # ------------------------------------------------------------------
    # Symmetric 3-column grid coordinates
    # ------------------------------------------------------------------
    # Each column block is 3.45" wide. Outer margin inside slide = 0.65"
    col_w = 3.45
    col_gap = 0.84
    c1_x = 0.65
    c2_x = c1_x + col_w + col_gap   # 4.94
    c3_x = c2_x + col_w + col_gap   # 9.23 (right edge = 12.68, right margin = 0.653)

    c1_cx = c1_x + col_w / 2        # 2.375
    c2_cx = c2_x + col_w / 2        # 6.665
    c3_cx = c3_x + col_w / 2        # 10.955

    # Spine inside each column (0.28" from left edge of parent box)
    spine_off = 0.28
    tick_len = 0.66
    child_w = col_w - spine_off - tick_len  # 2.51"

    # Row 1: Ultimate Parent (centered on c2_cx)
    p_w = 4.00
    p_h = 0.82
    p_x = c2_cx - p_w / 2
    p_y = 1.08
    p_bot = p_y + p_h               # 1.90

    # Distribution bus & Row 2 vertical drops
    bus_y = 2.22
    r2_y = 2.74
    r2_rect_h = 0.84
    r2_tri_h = 1.12                 # Triangle extends to y = 3.86 (base fits text comfortably)

    # ------------------------------------------------------------------
    # Draw ALL connector lines FIRST (so pills & boxes sit cleanly on top)
    # ------------------------------------------------------------------
    # Parent drop to horizontal bus
    add_line(slide, c2_cx, p_bot, c2_cx, bus_y, color=LINE_DARK, pt=1.5)
    # Horizontal bus spanning all 3 column centers
    add_line(slide, c1_cx, bus_y, c3_cx, bus_y, color=LINE_DARK, pt=1.5)
    # Vertical drops to Row 2
    add_line(slide, c1_cx, bus_y, c1_cx, r2_y, color=LINE_DARK, pt=1.5)
    add_line(slide, c2_cx, bus_y, c2_cx, r2_y, color=LINE_DARK, pt=1.5)
    add_line(slide, c3_cx, bus_y, c3_cx, r2_y, color=LINE_DARK, pt=1.5)

    # Mgmt rollover dashed side leader from center drop (15% Mgmt Rollover)
    add_line(slide, c2_cx + 0.28, 2.48, c2_cx + 0.68, 2.48, color=BRONZE, pt=1.1, dash="dash")

    # Row 3 Y positions (2 children per column)
    ch_h = 0.72
    ch1_y = 4.18
    ch1_cy = ch1_y + ch_h / 2       # 4.54
    ch2_y = 5.30
    ch2_cy = ch2_y + ch_h / 2       # 5.66

    # Column 1 spine & ticks
    s1_x = c1_x + spine_off
    add_line(slide, s1_x, r2_y + r2_rect_h, s1_x, ch2_cy, color=LINE_DARK, pt=1.4)
    add_line(slide, s1_x, ch1_cy, s1_x + tick_len, ch1_cy, color=LINE_DARK, pt=1.4)
    add_line(slide, s1_x, ch2_cy, s1_x + tick_len, ch2_cy, color=LINE_DARK, pt=1.4)

    # Column 2 spine & ticks (starts cleanly at bottom base of LP triangle)
    s2_x = c2_x + spine_off
    add_line(slide, s2_x, r2_y + r2_tri_h, s2_x, ch2_cy, color=LINE_DARK, pt=1.4)
    add_line(slide, s2_x, ch1_cy, s2_x + tick_len, ch1_cy, color=LINE_DARK, pt=1.4)
    add_line(slide, s2_x, ch2_cy, s2_x + tick_len, ch2_cy, color=LINE_DARK, pt=1.4)

    # Column 3 spine & ticks
    s3_x = c3_x + spine_off
    add_line(slide, s3_x, r2_y + r2_rect_h, s3_x, ch2_cy, color=LINE_DARK, pt=1.4)
    add_line(slide, s3_x, ch1_cy, s3_x + tick_len, ch1_cy, color=LINE_DARK, pt=1.4)
    add_line(slide, s3_x, ch2_cy, s3_x + tick_len, ch2_cy, color=LINE_DARK, pt=1.4)

    # ------------------------------------------------------------------
    # Draw Row 1 Parent
    # ------------------------------------------------------------------
    add_corp_box(
        slide,
        p_x,
        p_y,
        p_w,
        p_h,
        "Alderwood Global Holdings, Inc.",
        "DELAWARE CORPORATION  ·  ULTIMATE PARENT",
        is_parent=True,
    )

    # ------------------------------------------------------------------
    # Draw Row 2 Entities
    # ------------------------------------------------------------------
    add_corp_box(
        slide,
        c1_x,
        r2_y,
        col_w,
        r2_rect_h,
        "Alderwood North America Corp.",
        "DE · CORPORATION",
        is_parent=False,
    )
    add_lp_triangle(
        slide,
        c2_x,
        r2_y,
        col_w,
        r2_tri_h,
        "Alderwood",
        "Ventures, LP",
        "DE · LIMITED PARTNERSHIP",
    )
    add_corp_box(
        slide,
        c3_x,
        r2_y,
        col_w,
        r2_rect_h,
        "Alderwood Europe GmbH",
        "GERMANY · CORPORATION (GMBH)",
        is_parent=False,
    )

    # Row 2 Ownership % Pills
    add_ownership_pill(slide, c1_cx, 2.48, "100%", w=0.58, h=0.22, border=NAVY, text_color=NAVY)
    add_ownership_pill(slide, c2_cx, 2.48, "85%", w=0.54, h=0.22, border=BRONZE, text_color=BRONZE_DARK)
    add_ownership_pill(slide, c3_cx, 2.48, "100%", w=0.58, h=0.22, border=NAVY, text_color=NAVY)

    # Mgmt Rollover side callout
    roll_pill = add_rect(slide, c2_cx + 0.68, 2.365, 1.44, 0.23, fill=BRONZE_SOFT, line_color=BRONZE, line_pt=0.8)
    set_text_runs(
        roll_pill.text_frame,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "15% Mgmt Rollover",
                        "font": FONT_MONO,
                        "size": 6.6,
                        "bold": True,
                        "color": BRONZE_DARK,
                    }
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.02, 0.02, 0.0, 0.0),
    )

    # ------------------------------------------------------------------
    # Draw Row 3 Entities + % Pills
    # ------------------------------------------------------------------
    # Column 1 children (North America Corp.)
    ch1_x = s1_x + tick_len
    add_llc_pill(slide, ch1_x, ch1_y, child_w, ch_h, "Pacific Diagnostics, LLC", "DE · LLC")
    add_llc_pill(slide, ch1_x, ch2_y, child_w, ch_h, "Summit IP Licensing, LLC", "DE · LLC")
    add_ownership_pill(slide, s1_x + tick_len / 2, ch1_cy, "100%", w=0.54, h=0.21, border=TEAL, text_color=TEAL)
    add_ownership_pill(slide, s1_x + tick_len / 2, ch2_cy, "100%", w=0.54, h=0.21, border=TEAL, text_color=TEAL)

    # Column 2 children (Alderwood Ventures, LP)
    ch2_x = s2_x + tick_len
    add_jv_hexagon(slide, ch2_x, ch1_y, child_w, ch_h, "Helios MedTech JV", "UK · JOINT VENTURE")
    add_textbox(
        slide,
        ch2_x,
        ch1_y + ch_h + 0.04,
        child_w,
        0.22,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "40% External Partner",
                        "font": FONT_MONO,
                        "size": 6.6,
                        "bold": True,
                        "color": PLUM,
                    }
                ],
            }
        ],
    )
    add_llc_pill(slide, ch2_x, ch2_y, child_w, ch_h, "Apex Supply Chain, LLC", "DE · LLC")
    add_ownership_pill(slide, s2_x + tick_len / 2, ch1_cy, "60%", w=0.50, h=0.21, border=PLUM, text_color=PLUM_DARK)
    add_ownership_pill(slide, s2_x + tick_len / 2, ch2_cy, "100%", w=0.54, h=0.21, border=TEAL, text_color=TEAL)

    # Column 3 children (Alderwood Europe GmbH)
    ch3_x = s3_x + tick_len
    add_corp_box(slide, ch3_x, ch1_y, child_w, ch_h, "Rhine Valley Labs GmbH", "GERMANY · CORP", is_parent=False)
    add_llc_pill(slide, ch3_x, ch2_y, child_w, ch_h, "Nordic Clinical Services, LLC", "UK · LLC")
    add_textbox(
        slide,
        ch3_x,
        ch2_y + ch_h + 0.04,
        child_w,
        0.22,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "25% Minority Holder",
                        "font": FONT_MONO,
                        "size": 6.6,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )
    add_ownership_pill(slide, s3_x + tick_len / 2, ch1_cy, "100%", w=0.54, h=0.21, border=NAVY, text_color=NAVY)
    add_ownership_pill(slide, s3_x + tick_len / 2, ch2_cy, "75%", w=0.50, h=0.21, border=TEAL, text_color=TEAL)

    # ------------------------------------------------------------------
    # Bottom Compact Horizontal Entity & Ownership Legend Bar
    # ------------------------------------------------------------------
    leg_y = 6.46
    leg_h = 0.56
    add_rect(slide, 0.50, leg_y, SW - 1.00, leg_h, fill=WHITE, line_color=RULE, line_pt=0.9)

    # Legend label block on left
    add_rect(slide, 0.50, leg_y, 1.48, leg_h, fill=NAVY)
    add_textbox(
        slide,
        0.50,
        leg_y,
        1.48,
        leg_h,
        [
            {
                "align": PP_ALIGN.CENTER,
                "runs": [
                    {
                        "text": "ENTITY & KEY",
                        "font": FONT_MONO,
                        "size": 7.5,
                        "bold": True,
                        "color": WHITE,
                    }
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # 4 entity shape swatches + line swatch
    cy = leg_y + leg_h / 2
    items_x = [2.18, 4.18, 5.75, 8.20, 10.22]

    # 1. Rectangle = Corporation
    add_rect(slide, items_x[0], cy - 0.12, 0.42, 0.24, fill=NAVY, line_color=NAVY, line_pt=1.2)
    add_textbox(
        slide,
        items_x[0] + 0.50,
        leg_y,
        1.45,
        leg_h,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Corporation", "font": FONT_SANS, "size": 8.0, "bold": True, "color": INK},
                    {"text": "  (Inc./GmbH)", "font": FONT_MONO, "size": 6.2, "color": MUTED},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # 2. Pill = LLC
    add_pill(slide, items_x[1], cy - 0.12, 0.44, 0.24, fill=TEAL_SOFT, line_color=TEAL, line_pt=1.3)
    add_textbox(
        slide,
        items_x[1] + 0.52,
        leg_y,
        1.00,
        leg_h,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "LLC", "font": FONT_SANS, "size": 8.0, "bold": True, "color": INK},
                    {"text": "  (Pill)", "font": FONT_MONO, "size": 6.2, "color": MUTED},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # 3. Triangle = Limited Partnership
    add_triangle(slide, items_x[2], cy - 0.14, 0.40, 0.28, fill=BRONZE, line_color=BRONZE_DARK, line_pt=1.1)
    add_textbox(
        slide,
        items_x[2] + 0.48,
        leg_y,
        1.90,
        leg_h,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Limited Partnership", "font": FONT_SANS, "size": 8.0, "bold": True, "color": INK},
                    {"text": "  (LP)", "font": FONT_MONO, "size": 6.2, "color": MUTED},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # 4. Hexagon = Joint Venture
    add_hexagon(slide, items_x[3], cy - 0.13, 0.42, 0.26, fill=PLUM, line_color=PLUM_DARK, line_pt=1.1, adj=0.18)
    add_textbox(
        slide,
        items_x[3] + 0.50,
        leg_y,
        1.42,
        leg_h,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Joint Venture", "font": FONT_SANS, "size": 8.0, "bold": True, "color": INK},
                    {"text": "  (JV)", "font": FONT_MONO, "size": 6.2, "color": MUTED},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # Vertical divider before connector notation
    add_line(slide, items_x[4] - 0.18, leg_y + 0.12, items_x[4] - 0.18, leg_y + leg_h - 0.12, color=RULE, pt=0.9)

    # 5. Solid Line = Direct Equity Ownership %
    add_line(slide, items_x[4], cy, items_x[4] + 0.44, cy, color=LINE_DARK, pt=1.5)
    add_textbox(
        slide,
        items_x[4] + 0.52,
        leg_y,
        2.05,
        leg_h,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Direct Equity Ownership %", "font": FONT_SANS, "size": 8.0, "bold": True, "color": INK},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    add_footer(slide, 2, 3)


# ---------------------------------------------------------------------------
# SLIDE 3 — Entity Legend, Ownership Summary & Restructuring Notes
# ---------------------------------------------------------------------------
def build_slide_3(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, CANVAS)

    add_rect(slide, 0.0, 0.0, SW, 0.07, fill=NAVY)

    # Eyebrow & Headline
    add_textbox(
        slide,
        0.50,
        0.22,
        9.0,
        0.24,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "SCHEDULE A  ·  ENTITY REGISTER & LEGAL CHARTING STANDARDS",
                        "font": FONT_MONO,
                        "size": 8.0,
                        "bold": True,
                        "color": TEAL,
                    }
                ],
            }
        ],
    )
    add_textbox(
        slide,
        0.50,
        0.46,
        11.0,
        0.42,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "Ownership summary and entity classification key",
                        "font": FONT_SANS,
                        "size": 21,
                        "bold": True,
                        "color": INK,
                    }
                ],
            }
        ],
    )
    add_line(slide, 0.50, 0.96, SW - 0.50, 0.96, color=RULE, pt=0.9)

    # ------------------------------------------------------------------
    # LEFT COLUMN (55%): Official Entity & Equity Schedule Table
    # ------------------------------------------------------------------
    left_x = 0.50
    left_w = 7.05
    add_textbox(
        slide,
        left_x,
        1.12,
        left_w,
        0.26,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "ENTITY & DIRECT EQUITY SCHEDULE",
                        "font": FONT_MONO,
                        "size": 8.0,
                        "bold": True,
                        "color": NAVY,
                    }
                ],
            }
        ],
    )

    rows_data = [
        ("Entity Name", "Type", "Jurisdiction", "Direct Parent", "% Owned"),
        ("Alderwood Global Holdings, Inc.", "Corp", "US (DE)", "Ultimate Parent", "—"),
        ("Alderwood North America Corp.", "Corp", "US (DE)", "Global Holdings, Inc.", "100%"),
        ("Alderwood Ventures, LP", "LP", "US (DE)", "Global Holdings, Inc.", "85%"),
        ("Alderwood Europe GmbH", "Corp", "Germany", "Global Holdings, Inc.", "100%"),
        ("Pacific Diagnostics, LLC", "LLC", "US (DE)", "North America Corp.", "100%"),
        ("Summit IP Licensing, LLC", "LLC", "US (DE)", "North America Corp.", "100%"),
        ("Helios MedTech JV", "JV", "UK", "Ventures, LP", "60%"),
        ("Apex Supply Chain, LLC", "LLC", "US (DE)", "Ventures, LP", "100%"),
        ("Rhine Valley Labs GmbH", "Corp", "Germany", "Europe GmbH", "100%"),
        ("Nordic Clinical Services, LLC", "LLC", "UK", "Europe GmbH", "75%"),
    ]

    type_colors = {
        "Corp": NAVY,
        "LLC": TEAL,
        "LP": BRONZE_DARK,
        "JV": PLUM,
    }

    tbl_shape = slide.shapes.add_table(
        len(rows_data), 5, Inches(left_x), Inches(1.42), Inches(left_w), Inches(4.65)
    )
    tbl = tbl_shape.table
    col_widths = [2.42, 0.70, 0.98, 2.08, 0.87]
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)

    for ri, row in enumerate(rows_data):
        tbl.rows[ri].height = Inches(0.41 if ri == 0 else 0.42)
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            if ri == 0:
                cell.fill.fore_color.rgb = NAVY
                set_cell_border(cell, "B", "1E2D40", 12700)
                clear_cell_side_borders(cell, ("L", "R", "T"))
                align = PP_ALIGN.CENTER if ci in (1, 2, 4) else PP_ALIGN.LEFT
                set_text_runs(
                    cell.text_frame,
                    [
                        {
                            "align": align,
                            "runs": [
                                {
                                    "text": val,
                                    "font": FONT_MONO,
                                    "size": 7.5,
                                    "bold": True,
                                    "color": WHITE,
                                }
                            ],
                        }
                    ],
                    anchor=MSO_ANCHOR.MIDDLE,
                    margins=(0.08, 0.06, 0.02, 0.02),
                )
            else:
                cell.fill.fore_color.rgb = WHITE if ri % 2 == 1 else PANEL_BG
                set_cell_border(cell, "B", "E2E8F0", 6350)
                clear_cell_side_borders(cell, ("L", "R", "T"))

                if ci == 0:
                    font, size, bold, color, align = FONT_SANS, 8.2, (ri == 1), INK, PP_ALIGN.LEFT
                elif ci == 1:
                    font, size, bold, color, align = FONT_MONO, 7.3, True, type_colors.get(val, INK), PP_ALIGN.CENTER
                elif ci == 2:
                    font, size, bold, color, align = FONT_MONO, 7.2, False, MUTED, PP_ALIGN.CENTER
                elif ci == 3:
                    font, size, bold, color, align = FONT_SANS, 7.9, False, MUTED, PP_ALIGN.LEFT
                else:
                    font, size, bold, color, align = FONT_MONO, 7.8, True, INK, PP_ALIGN.CENTER

                set_text_runs(
                    cell.text_frame,
                    [
                        {
                            "align": align,
                            "runs": [
                                {
                                    "text": val,
                                    "font": font,
                                    "size": size,
                                    "bold": bold,
                                    "color": color,
                                }
                            ],
                        }
                    ],
                    anchor=MSO_ANCHOR.MIDDLE,
                    margins=(0.08, 0.06, 0.02, 0.02),
                )

    # Outer table frame border
    add_rect(slide, left_x, 1.42, left_w, 4.61, fill=None, line_color=RULE, line_pt=0.9)

    # Footnote box beneath table
    add_rect(slide, left_x, 6.20, left_w, 0.72, fill=WHITE, line_color=RULE, line_pt=0.8)
    add_rect(slide, left_x, 6.20, 0.06, 0.72, fill=BRONZE)
    add_textbox(
        slide,
        left_x + 0.18,
        6.28,
        left_w - 0.30,
        0.58,
        [
            {
                "align": PP_ALIGN.LEFT,
                "space_after": 2,
                "runs": [
                    {
                        "text": "NON-WHOLLY-OWNED STAKES",
                        "font": FONT_MONO,
                        "size": 7.0,
                        "bold": True,
                        "color": BRONZE_DARK,
                    }
                ],
            },
            {
                "align": PP_ALIGN.LEFT,
                "line_spacing": 1.25,
                "runs": [
                    {
                        "text": "Alderwood Ventures, LP holds a 15% management rollover interest. Helios MedTech JV is 40% owned by an external strategic partner. Nordic Clinical Services, LLC includes a 25% minority holder stake.",
                        "font": FONT_SANS,
                        "size": 7.8,
                        "color": MUTED,
                    }
                ],
            },
        ],
    )

    # ------------------------------------------------------------------
    # RIGHT COLUMN (45%): Visual Key & Legal Charting Standards
    # ------------------------------------------------------------------
    right_x = 7.85
    right_w = SW - 0.50 - right_x  # 4.983"

    # Card 1: Standard Entity Shapes
    c1_y, c1_h = 1.42, 2.58
    add_textbox(
        slide,
        right_x,
        1.12,
        right_w,
        0.26,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "VISUAL KEY & LEGAL CHARTING STANDARDS",
                        "font": FONT_MONO,
                        "size": 8.0,
                        "bold": True,
                        "color": NAVY,
                    }
                ],
            }
        ],
    )
    add_rect(slide, right_x, c1_y, right_w, c1_h, fill=WHITE, line_color=RULE, line_pt=0.9)
    add_rect(slide, right_x, c1_y, right_w, 0.045, fill=NAVY)

    add_textbox(
        slide,
        right_x + 0.22,
        c1_y + 0.14,
        right_w - 0.44,
        0.24,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "ENTITY CLASSIFICATION SHAPES",
                        "font": FONT_MONO,
                        "size": 7.0,
                        "bold": True,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )

    key_rows = [
        ("rect", "Corporation", "Inc., Corp., GmbH — separate corporate taxpayer & board governance."),
        ("pill", "Limited Liability Company", "LLC — flexible member-managed operating or IP holding vehicle."),
        ("tri", "Limited Partnership", "LP — GP/LP fund or rollover partnership structure."),
        ("hex", "Joint Venture / Trust", "JV / Trust — co-owned strategic venture or fiduciary vehicle."),
    ]
    for i, (kind, title, desc) in enumerate(key_rows):
        ry = c1_y + 0.46 + i * 0.51
        sx = right_x + 0.24
        if kind == "rect":
            add_rect(slide, sx, ry + 0.07, 0.48, 0.28, fill=NAVY, line_color=NAVY, line_pt=1.2)
        elif kind == "pill":
            add_pill(slide, sx, ry + 0.07, 0.48, 0.28, fill=TEAL_SOFT, line_color=TEAL, line_pt=1.3)
        elif kind == "tri":
            add_triangle(slide, sx + 0.03, ry + 0.04, 0.42, 0.34, fill=BRONZE, line_color=BRONZE_DARK, line_pt=1.2)
        elif kind == "hex":
            add_hexagon(slide, sx, ry + 0.06, 0.48, 0.30, fill=PLUM, line_color=PLUM_DARK, line_pt=1.2, adj=0.18)

        add_textbox(
            slide,
            sx + 0.64,
            ry + 0.01,
            right_w - 1.06,
            0.40,
            [
                {
                    "align": PP_ALIGN.LEFT,
                    "space_after": 1,
                    "runs": [
                        {
                            "text": title,
                            "font": FONT_SANS,
                            "size": 8.6,
                            "bold": True,
                            "color": INK,
                        }
                    ],
                },
                {
                    "align": PP_ALIGN.LEFT,
                    "runs": [
                        {
                            "text": desc,
                            "font": FONT_SANS,
                            "size": 7.2,
                            "color": MUTED,
                        }
                    ],
                },
            ],
        )

    # Card 2: Connector Line Notation
    c2_y, c2_h = 4.18, 1.02
    add_rect(slide, right_x, c2_y, right_w, c2_h, fill=WHITE, line_color=RULE, line_pt=0.9)
    add_rect(slide, right_x, c2_y, right_w, 0.045, fill=TEAL)

    add_textbox(
        slide,
        right_x + 0.22,
        c2_y + 0.14,
        right_w - 0.44,
        0.22,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "CONNECTOR LINE NOTATION",
                        "font": FONT_MONO,
                        "size": 7.0,
                        "bold": True,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )

    # Solid line sample
    add_line(slide, right_x + 0.24, c2_y + 0.50, right_x + 0.88, c2_y + 0.50, color=LINE_DARK, pt=1.6)
    add_textbox(
        slide,
        right_x + 1.02,
        c2_y + 0.38,
        right_w - 1.24,
        0.24,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Solid Line — ", "font": FONT_SANS, "size": 8.1, "bold": True, "color": INK},
                    {"text": "Direct equity ownership (%)", "font": FONT_SANS, "size": 8.0, "color": MUTED},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # Dashed line sample
    add_line(slide, right_x + 0.24, c2_y + 0.78, right_x + 0.88, c2_y + 0.78, color=BRONZE, pt=1.3, dash="dash")
    add_textbox(
        slide,
        right_x + 1.02,
        c2_y + 0.66,
        right_w - 1.24,
        0.24,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {"text": "Dashed Line — ", "font": FONT_SANS, "size": 8.1, "bold": True, "color": INK},
                    {"text": "Contractual / IP license or rollover", "font": FONT_SANS, "size": 8.0, "color": MUTED},
                ],
            }
        ],
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # Card 3: Closing Binder Verification Notes
    c3_y, c3_h = 5.38, 1.54
    add_rect(slide, right_x, c3_y, right_w, c3_h, fill=WHITE, line_color=RULE, line_pt=0.9)
    add_rect(slide, right_x, c3_y, right_w, 0.045, fill=PLUM)

    add_textbox(
        slide,
        right_x + 0.22,
        c3_y + 0.14,
        right_w - 0.44,
        0.22,
        [
            {
                "align": PP_ALIGN.LEFT,
                "runs": [
                    {
                        "text": "CLOSING BINDER VERIFICATION NOTES",
                        "font": FONT_MONO,
                        "size": 7.0,
                        "bold": True,
                        "color": MUTED,
                    }
                ],
            }
        ],
    )

    notes = [
        ("01", "Reconcile every percentage against signed stock ledgers, LLC operating agreements, and LP schedules."),
        ("02", "Flag minority and external JV stakes separately so economic vs. voting control is unambiguous."),
        ("03", "Confirm charter jurisdiction and entity suffix match current good-standing certificates pre-closing."),
    ]
    for i, (num, text) in enumerate(notes):
        ny = c3_y + 0.42 + i * 0.36
        add_textbox(
            slide,
            right_x + 0.22,
            ny,
            0.30,
            0.30,
            [
                {
                    "align": PP_ALIGN.LEFT,
                    "runs": [
                        {
                            "text": num,
                            "font": FONT_MONO,
                            "size": 7.5,
                            "bold": True,
                            "color": PLUM,
                        }
                    ],
                }
            ],
        )
        add_textbox(
            slide,
            right_x + 0.50,
            ny,
            right_w - 0.72,
            0.34,
            [
                {
                    "align": PP_ALIGN.LEFT,
                    "line_spacing": 1.15,
                    "runs": [
                        {
                            "text": text,
                            "font": FONT_SANS,
                            "size": 7.5,
                            "color": MUTED,
                        }
                    ],
                }
            ],
        )

    add_footer(slide, 3, 3)


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)

    build_slide_1(prs)
    build_slide_2(prs)
    build_slide_3(prs)

    prs.save(str(OUT_PPTX))
    print(f"Saved {OUT_PPTX}")


if __name__ == "__main__":
    main()
