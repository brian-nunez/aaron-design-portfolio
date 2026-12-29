"""Build the 3-slide 16:9 Legal Editorial PowerPoint case study:
Vanguard LLP — Litigation Exposure & Regulatory Compliance Briefing.
"""

from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Palette — Legal Editorial (flat shapes, zero drop shadows, WCAG AA+)
# ---------------------------------------------------------------------------
PARCHMENT     = RGBColor(0xF7, 0xF5, 0xF0)  # Canvas background
RECESSED      = RGBColor(0xF0, 0xED, 0xE6)  # Subtle recessed panel ("Before")
WHITE         = RGBColor(0xFF, 0xFF, 0xFF)  # Primary card surface
NAVY          = RGBColor(0x14, 0x21, 0x3D)  # Primary ink / headers / dark bar
NAVY_SOFT     = RGBColor(0xEE, 0xF1, 0xF6)  # Neutral status pill bg
NAVY_BORDER   = RGBColor(0xC5, 0xCD, 0xDC)
SLATE         = RGBColor(0x4A, 0x55, 0x68)  # Muted body ink
SLATE_LIGHT   = RGBColor(0x64, 0x74, 0x8B)  # Tertiary / metadata ink
OXBLOOD       = RGBColor(0x8B, 0x1E, 0x24)  # Legal accent / high risk
OXBLOOD_SOFT  = RGBColor(0xFA, 0xF0, 0xF0)  # Urgent tint bg
OXBLOOD_BDR   = RGBColor(0xDF, 0xB8, 0xBA)
FOREST        = RGBColor(0x1B, 0x5E, 0x3A)  # Cleared / pass / resolved
FOREST_SOFT   = RGBColor(0xEC, 0xF4, 0xEF)
FOREST_BDR    = RGBColor(0xB8, 0xD6, 0xC4)
AMBER         = RGBColor(0x8A, 0x53, 0x00)  # In review / caution
AMBER_SOFT    = RGBColor(0xFD, 0xF6, 0xE8)
AMBER_BDR     = RGBColor(0xE4, 0xCC, 0x9B)
HAIRLINE      = RGBColor(0xD8, 0xD3, 0xC8)  # Subtle hairline dividers
HAIRLINE_DARK = RGBColor(0xC2, 0xBC, 0xAE)
ROW_ALT       = RGBColor(0xFA, 0xF9, 0xF6)
HIGHLIGHT_BAD = RGBColor(0xF6, 0xE8, 0xA8)  # Deliberately noisy legacy highlight
HIGHLIGHT_CY  = RGBColor(0xD7, 0xEC, 0xF2)
HIGHLIGHT_GR  = RGBColor(0xE4, 0xE2, 0xDC)
CREAM_TEXT    = RGBColor(0xE8, 0xE2, 0xD6)

# Fonts — installed Linux families only
FONT_SERIF = "Liberation Serif"
FONT_SANS  = "Liberation Sans"
FONT_MONO  = "JetBrainsMono NF"

# Slide geometry (16:9 widescreen)
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = Inches(0.65)
CONTENT_W = SLIDE_W - 2 * MARGIN_X  # 12.033"

OUT_DIR = Path("/home/brian/workspace/aaron/site/assets/legal-briefing")
OUT_PPTX = OUT_DIR / "legal-briefing.pptx"


# ---------------------------------------------------------------------------
# Low-level XML helpers — guarantee 100% flat shapes (zero shadows)
# ---------------------------------------------------------------------------
def strip_shadow(shape) -> None:
    """Remove PowerPoint/LibreOffice default theme shadows completely."""
    shape.shadow.inherit = False
    el = shape._element

    # Zero out p:style/a:effectRef if present
    style = el.find(qn("p:style"))
    if style is not None:
        effect_ref = style.find(qn("a:effectRef"))
        if effect_ref is not None:
            effect_ref.set("idx", "0")

    # Ensure explicit empty <a:effectLst/> inside spPr
    sp_pr = el.find(qn("p:spPr"))
    if sp_pr is not None:
        for existing in sp_pr.findall(qn("a:effectLst")):
            sp_pr.remove(existing)
        for existing in sp_pr.findall(qn("a:effectDag")):
            sp_pr.remove(existing)
        sp_pr.append(etree.Element(qn("a:effectLst")))


def set_letter_spacing(run, spc_hundredths: int) -> None:
    """Set character tracking on a run (e.g., 100 = 1pt tracking)."""
    r_pr = run._r.get_or_add_rPr()
    r_pr.set("spc", str(spc_hundredths))


def set_slide_bg(slide, color: RGBColor) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(
    slide,
    x,
    y,
    w,
    h,
    fill=None,
    line_color=None,
    line_pt: float = 0.75,
    rounded: bool = False,
    radius: float = 0.08,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, x, y, w, h)
    if rounded:
        shp.adjustments[0] = radius
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    strip_shadow(shp)
    return shp


def add_line(slide, x, y, w, h=Pt(0.75), color=HAIRLINE):
    """Thin flat rectangle acting as a razor-sharp horizontal or vertical rule."""
    return add_rect(slide, x, y, w, h, fill=color, line_color=None)


def add_textbox(
    slide,
    x,
    y,
    w,
    h,
    text: str = "",
    font: str = FONT_SANS,
    size: float = 11,
    color: RGBColor = SLATE,
    bold: bool = False,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.15,
    tracking: int = 0,
    margin=(0, 0, 0, 0),
):
    tb = slide.shapes.add_textbox(x, y, w, h)
    strip_shadow(tb)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])

    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    if text:
        r = p.add_run()
        r.text = text
        r.font.name = font
        r.font.size = Pt(size)
        r.font.color.rgb = color
        r.font.bold = bold
        r.font.italic = italic
        if tracking:
            set_letter_spacing(r, tracking)
    return tb


def add_run(
    p,
    text: str,
    font: str = FONT_SANS,
    size: float = 10,
    color: RGBColor = SLATE,
    bold: bool = False,
    italic: bool = False,
    tracking: int = 0,
    highlight_rgb: RGBColor | None = None,
):
    r = p.add_run()
    r.text = text
    r.font.name = font
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.font.bold = bold
    r.font.italic = italic
    if tracking:
        set_letter_spacing(r, tracking)
    if highlight_rgb is not None:
        r_pr = r._r.get_or_add_rPr()
        hl = etree.SubElement(r_pr, qn("a:highlight"))
        srgb = etree.SubElement(hl, qn("a:srgbClr"))
        srgb.set("val", f"{highlight_rgb[0]:02X}{highlight_rgb[1]:02X}{highlight_rgb[2]:02X}")
    return r


def add_pill(
    slide,
    x,
    y,
    w,
    h,
    text: str,
    bg_color: RGBColor,
    text_color: RGBColor,
    border_color: RGBColor | None = None,
    size: float = 7.5,
    bold: bool = True,
    tracking: int = 60,
):
    pill = add_rect(
        slide,
        x,
        y,
        w,
        h,
        fill=bg_color,
        line_color=border_color,
        line_pt=0.75,
        rounded=True,
        radius=0.18,
    )
    tf = pill.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.0)
    tf.margin_bottom = Inches(0.0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_run(p, text, font=FONT_MONO, size=size, color=text_color, bold=bold, tracking=tracking)
    return pill


def add_running_chrome(slide, eyebrow: str, page_num: str, show_top_bar: bool = True) -> None:
    if show_top_bar:
        add_line(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.07), NAVY)
        add_line(slide, Inches(0), Inches(0), Inches(2.5), Inches(0.07), OXBLOOD)

    # Top running header
    if eyebrow:
        add_textbox(
            slide,
            MARGIN_X,
            Inches(0.32),
            Inches(8.0),
            Inches(0.24),
            text=eyebrow,
            font=FONT_MONO,
            size=8.0,
            color=OXBLOOD,
            bold=True,
            tracking=110,
        )
        add_textbox(
            slide,
            Inches(9.0),
            Inches(0.32),
            Inches(3.683),
            Inches(0.24),
            text="VANGUARD LLP  ·  Q4 2026",
            font=FONT_MONO,
            size=7.5,
            color=SLATE_LIGHT,
            bold=False,
            align=PP_ALIGN.RIGHT,
            tracking=90,
        )

    # Bottom footer
    add_line(slide, MARGIN_X, Inches(7.00), CONTENT_W, Pt(0.75), HAIRLINE)
    add_textbox(
        slide,
        MARGIN_X,
        Inches(7.07),
        Inches(9.5),
        Inches(0.24),
        text="VANGUARD LLP   |   AUDIT & RISK COMMITTEE BRIEFING   |   PRIVILEGED & CONFIDENTIAL",
        font=FONT_MONO,
        size=7.0,
        color=SLATE_LIGHT,
        tracking=80,
    )
    add_textbox(
        slide,
        Inches(11.3),
        Inches(7.07),
        Inches(1.383),
        Inches(0.24),
        text=page_num,
        font=FONT_MONO,
        size=7.5,
        color=NAVY,
        bold=True,
        align=PP_ALIGN.RIGHT,
        tracking=90,
    )


# ---------------------------------------------------------------------------
# Slide 1 — Cover & Legal KPI Strip
# ---------------------------------------------------------------------------
def build_slide_1(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PARCHMENT)

    # Architectural top accent bar
    add_line(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.11), NAVY)
    add_line(slide, Inches(0), Inches(0), Inches(3.25), Inches(0.11), OXBLOOD)

    # Left-side subtle vertical Oxblood rule next to main title block
    add_line(slide, MARGIN_X, Inches(1.22), Inches(0.055), Inches(2.36), OXBLOOD)

    # Eyebrow
    add_textbox(
        slide,
        Inches(0.92),
        Inches(0.86),
        Inches(7.5),
        Inches(0.28),
        text="VANGUARD LLP  ·  LITIGATION & REGULATORY PRACTICE",
        font=FONT_MONO,
        size=8.8,
        color=OXBLOOD,
        bold=True,
        tracking=120,
    )

    # Main Title
    add_textbox(
        slide,
        Inches(0.92),
        Inches(1.20),
        Inches(7.75),
        Inches(1.90),
        text="Q4 Litigation Exposure &\nCompliance Briefing",
        font=FONT_SERIF,
        size=42,
        color=NAVY,
        bold=True,
        line_spacing=1.06,
    )

    # Subtitle
    add_textbox(
        slide,
        Inches(0.92),
        Inches(3.04),
        Inches(7.35),
        Inches(0.82),
        text=(
            "Plain-language risk synthesis, statutory deadline governance, and "
            "matter resolution metrics for the Audit & Risk Committee."
        ),
        font=FONT_SANS,
        size=13.5,
        color=SLATE,
        line_spacing=1.32,
    )

    # Right-side Editorial Dossier Card (balances the cover composition)
    card_x, card_y, card_w, card_h = Inches(9.12), Inches(0.88), Inches(3.563), Inches(3.74)
    add_rect(slide, card_x, card_y, card_w, card_h, fill=NAVY, line_color=None)
    add_line(slide, card_x, card_y, card_w, Inches(0.07), OXBLOOD)

    add_textbox(
        slide,
        card_x + Inches(0.30),
        card_y + Inches(0.30),
        card_w - Inches(0.60),
        Inches(0.24),
        text="COMMITTEE DOSSIER",
        font=FONT_MONO,
        size=8.0,
        color=CREAM_TEXT,
        bold=True,
        tracking=120,
    )
    add_textbox(
        slide,
        card_x + Inches(0.30),
        card_y + Inches(0.58),
        card_w - Inches(0.60),
        Inches(0.42),
        text="Privilege & Governance",
        font=FONT_SERIF,
        size=19,
        color=WHITE,
        bold=True,
    )
    add_line(slide, card_x + Inches(0.30), card_y + Inches(1.10), card_w - Inches(0.60), Pt(0.75), RGBColor(0x35, 0x45, 0x66))

    toc_items = [
        ("01", "Executive Cover & KPIs", "Reserve posture & headline audit score"),
        ("02", "Verbiage & Color Hierarchy", "Dense legalese → plain-language brief"),
        ("03", "Scorecard & Matter Matrix", "Active reserves, deadlines & clearance"),
    ]
    row_y = card_y + Inches(1.32)
    for num, heading, sub in toc_items:
        add_textbox(
            slide,
            card_x + Inches(0.30),
            row_y,
            Inches(0.38),
            Inches(0.30),
            text=num,
            font=FONT_MONO,
            size=9.5,
            color=RGBColor(0xE0, 0xA8, 0xAB),
            bold=True,
        )
        add_textbox(
            slide,
            card_x + Inches(0.68),
            row_y - Inches(0.02),
            card_w - Inches(0.95),
            Inches(0.26),
            text=heading,
            font=FONT_SANS,
            size=10.5,
            color=WHITE,
            bold=True,
        )
        add_textbox(
            slide,
            card_x + Inches(0.68),
            row_y + Inches(0.23),
            card_w - Inches(0.95),
            Inches(0.24),
            text=sub,
            font=FONT_SANS,
            size=8.5,
            color=RGBColor(0xBC, 0xC6, 0xD6),
        )
        row_y += Inches(0.68)

    add_line(slide, card_x + Inches(0.30), card_y + Inches(3.26), card_w - Inches(0.60), Pt(0.75), RGBColor(0x35, 0x45, 0x66))
    add_textbox(
        slide,
        card_x + Inches(0.30),
        card_y + Inches(3.38),
        card_w - Inches(0.60),
        Inches(0.24),
        text="DOCKET REF: VLP-2026-Q4-ARC",
        font=FONT_MONO,
        size=7.0,
        color=RGBColor(0xBC, 0xC6, 0xD6),
        tracking=80,
    )

    # Metadata row with hairline dividers
    meta_y = Inches(4.06)
    add_line(slide, MARGIN_X, meta_y, Inches(8.10), Pt(0.75), HAIRLINE_DARK)
    add_line(slide, MARGIN_X, meta_y + Inches(0.56), Inches(8.10), Pt(0.75), HAIRLINE_DARK)

    meta_items = [
        ("PREPARED FOR", "Audit & Risk Committee", Inches(0.65), Inches(2.75)),
        ("SCOPE", "US Federal · EU GDPR · SEC", Inches(3.52), Inches(3.05)),
        ("PERIOD", "Q4 2026", Inches(6.72), Inches(2.00)),
    ]
    for label, val, mx, mw in meta_items:
        add_textbox(
            slide, mx, meta_y + Inches(0.10), mw, Inches(0.18),
            text=label, font=FONT_MONO, size=7.0, color=SLATE_LIGHT, bold=True, tracking=90
        )
        add_textbox(
            slide, mx, meta_y + Inches(0.28), mw, Inches(0.24),
            text=val, font=FONT_SANS, size=10.5, color=NAVY, bold=True
        )
    add_line(slide, Inches(3.36), meta_y + Inches(0.12), Pt(0.75), Inches(0.33), HAIRLINE_DARK)
    add_line(slide, Inches(6.55), meta_y + Inches(0.12), Pt(0.75), Inches(0.33), HAIRLINE_DARK)

    # Bottom 3-KPI Strip Card
    kpi_x, kpi_y, kpi_w, kpi_h = MARGIN_X, Inches(5.06), CONTENT_W, Inches(1.66)
    add_rect(slide, kpi_x, kpi_y, kpi_w, kpi_h, fill=WHITE, line_color=HAIRLINE, line_pt=0.75)
    add_line(slide, kpi_x, kpi_y, kpi_w, Inches(0.05), NAVY)

    col_w = kpi_w / 3
    kpis = [
        ("$18.4M", "Reserve Reduced 42% YoY", "PRIOR YEAR RESERVE: $31.7M", NAVY, FOREST),
        ("14 → 3", "Active Matters Closed", "78.6% RESOLUTION RATE IN FY26", NAVY, SLATE_LIGHT),
        ("98.6%", "Compliance Audit Score", "0 MATERIAL DEFICIENCIES", FOREST, FOREST),
    ]
    for i, (num, title, note, num_color, note_color) in enumerate(kpis):
        cx = kpi_x + col_w * i
        if i > 0:
            add_line(slide, cx, kpi_y + Inches(0.28), Pt(0.75), kpi_h - Inches(0.56), HAIRLINE)
        add_textbox(
            slide, cx + Inches(0.42), kpi_y + Inches(0.24), col_w - Inches(0.75), Inches(0.66),
            text=num, font=FONT_SERIF, size=39, color=num_color, bold=True, valign=MSO_ANCHOR.BOTTOM
        )
        add_textbox(
            slide, cx + Inches(0.42), kpi_y + Inches(0.95), col_w - Inches(0.75), Inches(0.28),
            text=title, font=FONT_SANS, size=11.5, color=NAVY, bold=True
        )
        add_textbox(
            slide, cx + Inches(0.42), kpi_y + Inches(1.24), col_w - Inches(0.75), Inches(0.24),
            text=note, font=FONT_MONO, size=7.2, color=note_color, bold=True, tracking=70
        )

    add_running_chrome(slide, "", "01 / 03", show_top_bar=False)


# ---------------------------------------------------------------------------
# Slide 2 — Legal Verbiage & Color Hierarchy Transformation (Before → After)
# ---------------------------------------------------------------------------
def build_slide_2(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PARCHMENT)
    add_running_chrome(slide, "02  ·  VERBIAGE & COLOR HIERARCHY", "02 / 03")

    # Headline
    add_textbox(
        slide,
        MARGIN_X,
        Inches(0.60),
        CONTENT_W,
        Inches(0.56),
        text="From dense legalese to clear executive action in five seconds",
        font=FONT_SERIF,
        size=25.5,
        color=NAVY,
        bold=True,
    )
    add_line(slide, MARGIN_X, Inches(1.18), CONTENT_W, Pt(0.75), HAIRLINE_DARK)
    add_line(slide, MARGIN_X, Inches(1.18), Inches(1.4), Inches(0.03), OXBLOOD)

    panel_y = Inches(1.40)
    panel_h = Inches(5.32)
    panel_w = Inches(5.74)

    # ── LEFT PANEL: BEFORE · RAW LEGAL MEMO ───────────────────────────────
    lx = MARGIN_X
    add_rect(slide, lx, panel_y, panel_w, panel_h, fill=RECESSED, line_color=HAIRLINE_DARK, line_pt=0.75)
    add_line(slide, lx, panel_y, panel_w, Inches(0.055), SLATE_LIGHT)

    add_textbox(
        slide, lx + Inches(0.28), panel_y + Inches(0.20), Inches(3.2), Inches(0.26),
        text="BEFORE  ·  RAW LEGAL MEMO", font=FONT_MONO, size=8.2, color=SLATE, bold=True, tracking=90
    )
    add_pill(
        slide, lx + panel_w - Inches(2.42), panel_y + Inches(0.18), Inches(2.14), Inches(0.28),
        "162 words · Passive", bg_color=WHITE, text_color=SLATE, border_color=HAIRLINE_DARK, size=6.8, tracking=40
    )

    # Cluttered memo document box
    doc_x, doc_y, doc_w, doc_h = lx + Inches(0.28), panel_y + Inches(0.58), panel_w - Inches(0.56), Inches(3.38)
    add_rect(slide, doc_x, doc_y, doc_w, doc_h, fill=WHITE, line_color=HAIRLINE_DARK, line_pt=0.75)

    add_textbox(
        slide, doc_x + Inches(0.22), doc_y + Inches(0.14), doc_w - Inches(0.44), Inches(0.22),
        text="MEMORANDUM  ·  SECTION 14(b)(iii) COMPLIANCE REVIEW  ·  DRAFT",
        font=FONT_MONO, size=6.6, color=SLATE_LIGHT, bold=True, tracking=60
    )
    add_line(slide, doc_x + Inches(0.22), doc_y + Inches(0.39), doc_w - Inches(0.44), Pt(0.5), HAIRLINE)

    # Realistic 162-word dense passive legal memo with deliberately muddy highlights
    memo_tb = slide.shapes.add_textbox(
        doc_x + Inches(0.22), doc_y + Inches(0.50), doc_w - Inches(0.44), doc_h - Inches(0.62)
    )
    strip_shadow(memo_tb)
    tf = memo_tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)

    p1 = tf.paragraphs[0]
    p1.line_spacing = 1.28
    p1.space_after = Pt(6)
    add_run(p1, "Pursuant to Section 14(b)(iii) ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p1, "of the Cross-Border Data Governance Protocol, and ", font=FONT_SERIF, size=9.2, color=SLATE, highlight_rgb=HIGHLIGHT_GR)
    add_run(p1, "notwithstanding the foregoing provisions ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p1, "contained within the legacy vendor addendum dated March 4, 2024, ", font=FONT_SERIF, size=9.2, color=SLATE, highlight_rgb=HIGHLIGHT_CY)
    add_run(p1, "it is hereby advised that consideration be given to the submission of a formal remediation notification ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p1, "by the responsible operating subsidiary in order to mitigate potential regulatory exposure ", font=FONT_SERIF, size=9.2, color=SLATE, highlight_rgb=HIGHLIGHT_BAD)
    add_run(p1, "arising under Article 83 of the EU GDPR. ", font=FONT_SERIF, size=9.2, color=SLATE)

    p2 = tf.add_paragraph()
    p2.line_spacing = 1.28
    add_run(p2, "In the event that the aforementioned documentation ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p2, "is not remitted prior to the statutory cut-off of October 15, 2026, ", font=FONT_SERIF, size=9.2, color=SLATE, highlight_rgb=HIGHLIGHT_GR)
    add_run(p2, "administrative sanctions may be assessed in an amount up to the currently reserved exposure of $4.8 million. ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p2, "Separately, ", font=FONT_SERIF, size=9.2, color=SLATE, highlight_rgb=HIGHLIGHT_CY)
    add_run(p2, "it should be noted that the SEC Disclosure Inquiry has been concluded ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p2, "without enforcement recommendation pursuant to the Division's no-action correspondence, ", font=FONT_SERIF, size=9.2, color=SLATE, highlight_rgb=HIGHLIGHT_BAD)
    add_run(p2, "and no further capital allocation is anticipated at this time, ", font=FONT_SERIF, size=9.2, color=SLATE)
    add_run(p2, "subject to periodic review by counsel and confirmation by the Committee at its next scheduled session.", font=FONT_SERIF, size=9.2, color=SLATE)

    # Diagnosis section below memo box
    add_textbox(
        slide, lx + Inches(0.28), panel_y + Inches(4.12), Inches(4.0), Inches(0.20),
        text="DIAGNOSIS  ·  WHY EXECUTIVES MISS THE RISK",
        font=FONT_MONO, size=7.0, color=SLATE_LIGHT, bold=True, tracking=80
    )
    diag_y = panel_y + Inches(4.40)
    add_pill(slide, lx + Inches(0.28), diag_y, Inches(1.66), Inches(0.30),
             "PASSIVE LEGALESE", bg_color=WHITE, text_color=SLATE, border_color=HAIRLINE_DARK, size=6.6, tracking=40)
    add_pill(slide, lx + Inches(2.04), diag_y, Inches(1.64), Inches(0.30),
             "BURIED DEADLINE", bg_color=OXBLOOD_SOFT, text_color=OXBLOOD, border_color=OXBLOOD_BDR, size=6.6, tracking=40)
    add_pill(slide, lx + Inches(3.78), diag_y, Inches(1.68), Inches(0.30),
             "NO COLOR SIGNAL", bg_color=AMBER_SOFT, text_color=AMBER, border_color=AMBER_BDR, size=6.6, tracking=40)

    add_textbox(
        slide, lx + Inches(0.28), panel_y + Inches(4.84), panel_w - Inches(0.56), Inches(0.30),
        text="Average committee scan time: ~45 seconds. Competing highlights obscure the deadline.",
        font=FONT_SANS, size=8.6, color=SLATE, italic=True, line_spacing=1.2
    )

    # ── CENTER TRANSFORMATION ARROW ───────────────────────────────────────
    arrow_x = lx + panel_w + Inches(0.085)
    arrow_y = panel_y + panel_h / 2 - Inches(0.20)
    circle = add_rect(slide, arrow_x, arrow_y, Inches(0.39), Inches(0.39), fill=NAVY, rounded=True, radius=0.5)
    ctf = circle.text_frame
    ctf.word_wrap = False
    ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ctf.margin_left = ctf.margin_right = ctf.margin_top = ctf.margin_bottom = Inches(0)
    cp = ctf.paragraphs[0]
    cp.alignment = PP_ALIGN.CENTER
    add_run(cp, "→", font=FONT_SANS, size=15, color=WHITE, bold=True)

    # ── RIGHT PANEL: AFTER · PLAIN-LANGUAGE EXECUTIVE BRIEF ───────────────
    rx = arrow_x + Inches(0.468)
    add_rect(slide, rx, panel_y, panel_w, panel_h, fill=WHITE, line_color=HAIRLINE_DARK, line_pt=0.75)
    add_line(slide, rx, panel_y, panel_w, Inches(0.055), NAVY)

    add_textbox(
        slide, rx + Inches(0.28), panel_y + Inches(0.20), Inches(3.4), Inches(0.26),
        text="AFTER  ·  PLAIN-LANGUAGE BRIEF", font=FONT_MONO, size=8.2, color=NAVY, bold=True, tracking=90
    )
    add_pill(
        slide, rx + panel_w - Inches(2.26), panel_y + Inches(0.18), Inches(1.98), Inches(0.28),
        "48 words · 70% shorter", bg_color=FOREST_SOFT, text_color=FOREST, border_color=FOREST_BDR, size=6.7, tracking=35
    )

    # Block 1: Oxblood HIGH RISK action item
    b1_y = panel_y + Inches(0.60)
    add_rect(slide, rx + Inches(0.28), b1_y, panel_w - Inches(0.56), Inches(1.02), fill=OXBLOOD_SOFT, line_color=OXBLOOD_BDR, line_pt=0.6)
    add_line(slide, rx + Inches(0.28), b1_y, Inches(0.065), Inches(1.02), OXBLOOD)
    add_textbox(
        slide, rx + Inches(0.48), b1_y + Inches(0.14), Inches(3.2), Inches(0.20),
        text="HIGH RISK  ·  OCT 15 STATUTORY DEADLINE",
        font=FONT_MONO, size=7.2, color=OXBLOOD, bold=True, tracking=80
    )
    add_pill(
        slide, rx + panel_w - Inches(1.52), b1_y + Inches(0.12), Inches(1.08), Inches(0.22),
        "GDPR ART. 83", bg_color=OXBLOOD, text_color=WHITE, size=6.2, tracking=35
    )
    add_textbox(
        slide, rx + Inches(0.48), b1_y + Inches(0.39), panel_w - Inches(0.96), Inches(0.50),
        text="File the EU Data Transfer remediation notice by October 15, 2026 to avoid up to $4.8M in Article 83 penalties.",
        font=FONT_SANS, size=10.2, color=NAVY, bold=True, line_spacing=1.24
    )

    # Block 2: Verbiage Edit (Navy)
    b2_y = panel_y + Inches(1.80)
    add_line(slide, rx + Inches(0.28), b2_y, Inches(0.065), Inches(0.96), NAVY)
    add_textbox(
        slide, rx + Inches(0.48), b2_y + Inches(0.04), panel_w - Inches(0.84), Inches(0.22),
        text="VERBIAGE EDIT  ·  ACTIVE VOICE & FULL ACCURACY",
        font=FONT_MONO, size=7.2, color=NAVY, bold=True, tracking=80
    )
    add_textbox(
        slide, rx + Inches(0.48), b2_y + Inches(0.30), panel_w - Inches(0.84), Inches(0.60),
        text="Replaced a 162-word passive clause with three active-voice statements. Statutory citations (§14(b)(iii), Art. 83) and exact reserve figures are preserved without loss of legal precision.",
        font=FONT_SANS, size=9.6, color=SLATE, line_spacing=1.28
    )

    add_line(slide, rx + Inches(0.28), panel_y + Inches(2.90), panel_w - Inches(0.56), Pt(0.75), HAIRLINE)

    # Block 3: Color Hierarchy (Forest Green cleared + semantic key)
    b3_y = panel_y + Inches(3.04)
    add_line(slide, rx + Inches(0.28), b3_y, Inches(0.065), Inches(1.06), FOREST)
    add_textbox(
        slide, rx + Inches(0.48), b3_y + Inches(0.04), panel_w - Inches(0.84), Inches(0.22),
        text="COLOR HIERARCHY  ·  ONE COLOR, ONE MEANING",
        font=FONT_MONO, size=7.2, color=FOREST, bold=True, tracking=80
    )
    add_textbox(
        slide, rx + Inches(0.48), b3_y + Inches(0.30), panel_w - Inches(0.84), Inches(0.38),
        text="SEC Disclosure Inquiry is cleared via No-Action Letter — zero reserve required. Semantic color is restricted strictly to decision state:",
        font=FONT_SANS, size=9.6, color=SLATE, line_spacing=1.24
    )

    # 3-swatch semantic legend row
    leg_y = b3_y + Inches(0.78)
    legend = [
        (OXBLOOD, "Oxblood · Urgent Risk", Inches(0.48), Inches(1.72)),
        (NAVY,    "Navy · Legal Status",   Inches(2.24), Inches(1.56)),
        (FOREST,  "Green · Cleared Item",  Inches(3.84), Inches(1.58)),
    ]
    for swatch_col, label, off_x, lw in legend:
        add_rect(slide, rx + off_x, leg_y + Inches(0.03), Inches(0.12), Inches(0.12), fill=swatch_col)
        add_textbox(
            slide, rx + off_x + Inches(0.18), leg_y, lw - Inches(0.18), Inches(0.20),
            text=label, font=FONT_MONO, size=6.6, color=NAVY, bold=True, tracking=20,
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Bottom explicit COMMITTEE DECISION bar inside After card
    dec_y = panel_y + Inches(4.32)
    dec_h = Inches(0.76)
    add_rect(slide, rx + Inches(0.28), dec_y, panel_w - Inches(0.56), dec_h, fill=NAVY)
    add_line(slide, rx + Inches(0.28), dec_y, Inches(0.075), dec_h, OXBLOOD)
    add_textbox(
        slide, rx + Inches(0.48), dec_y + Inches(0.11), Inches(3.5), Inches(0.18),
        text="COMMITTEE DECISION", font=FONT_MONO, size=6.8, color=RGBColor(0xE6, 0xC2, 0xC4), bold=True, tracking=110
    )
    add_textbox(
        slide, rx + Inches(0.48), dec_y + Inches(0.32), panel_w - Inches(0.96), Inches(0.34),
        text="Approve EU DPA remediation filing for GC sign-off by October 12.",
        font=FONT_SANS, size=10.2, color=WHITE, bold=True
    )


# ---------------------------------------------------------------------------
# Slide 3 — Legal KPI Scorecard & Matter Resolution Matrix
# ---------------------------------------------------------------------------
def build_slide_3(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PARCHMENT)
    add_running_chrome(slide, "03  ·  SCORECARD & MATTER MATRIX", "03 / 03")

    # Headline
    add_textbox(
        slide,
        MARGIN_X,
        Inches(0.60),
        CONTENT_W,
        Inches(0.56),
        text="Active exposure dropped 42% while meeting 100% of statutory deadlines",
        font=FONT_SERIF,
        size=25.5,
        color=NAVY,
        bold=True,
    )
    add_line(slide, MARGIN_X, Inches(1.18), CONTENT_W, Pt(0.75), HAIRLINE_DARK)
    add_line(slide, MARGIN_X, Inches(1.18), Inches(1.4), Inches(0.03), OXBLOOD)

    # ── Top 4-KPI Row ─────────────────────────────────────────────────────
    gap = Inches(0.24)
    kpi_w = (CONTENT_W - 3 * gap) / 4
    kpi_y = Inches(1.40)
    kpi_h = Inches(1.26)

    top_kpis = [
        ("$18.4M",  "Total Reserve",    "▼ $13.3M vs. Q4 2025",          NAVY,   NAVY),
        ("-42%",    "YoY Exposure",     "$31.7M → $18.4M tracked",       FOREST, FOREST),
        ("31 Days", "Avg. Resolution",  "14 days faster vs. prior yr",   NAVY,   SLATE_LIGHT),
        ("100%",    "Deadlines Met",    "14 / 14 filings on schedule",   FOREST, FOREST),
    ]
    for i, (num, label, sub, accent, sub_col) in enumerate(top_kpis):
        kx = MARGIN_X + i * (kpi_w + gap)
        add_rect(slide, kx, kpi_y, kpi_w, kpi_h, fill=WHITE, line_color=HAIRLINE, line_pt=0.75)
        add_line(slide, kx, kpi_y, kpi_w, Inches(0.05), accent)
        add_textbox(
            slide, kx + Inches(0.24), kpi_y + Inches(0.16), kpi_w - Inches(0.40), Inches(0.52),
            text=num, font=FONT_SERIF, size=31, color=accent, bold=True
        )
        add_textbox(
            slide, kx + Inches(0.24), kpi_y + Inches(0.72), kpi_w - Inches(0.40), Inches(0.24),
            text=label, font=FONT_SANS, size=10.5, color=NAVY, bold=True
        )
        add_textbox(
            slide, kx + Inches(0.24), kpi_y + Inches(0.95), kpi_w - Inches(0.40), Inches(0.20),
            text=sub, font=FONT_MONO, size=6.9, color=sub_col, bold=True, tracking=25
        )

    # ── Matter Resolution Table (Pure horizontal hairlines, right-aligned numbers)
    tbl_card_y = Inches(2.86)
    tbl_card_h = Inches(2.90)
    add_rect(slide, MARGIN_X, tbl_card_y, CONTENT_W, tbl_card_h, fill=WHITE, line_color=HAIRLINE, line_pt=0.75)

    # Table card top meta strip
    add_textbox(
        slide, MARGIN_X + Inches(0.28), tbl_card_y + Inches(0.16), Inches(5.5), Inches(0.22),
        text="MATTER RESOLUTION MATRIX  ·  Q4 2026 PORTFOLIO",
        font=FONT_MONO, size=7.6, color=NAVY, bold=True, tracking=90
    )
    add_textbox(
        slide, MARGIN_X + CONTENT_W - Inches(3.28), tbl_card_y + Inches(0.16), Inches(3.0), Inches(0.22),
        text="RESERVES IN USD ($M)",
        font=FONT_MONO, size=7.0, color=SLATE_LIGHT, align=PP_ALIGN.RIGHT, tracking=80
    )

    # Column X coordinates & widths (inside card with 0.28" padding each side)
    tx0 = MARGIN_X + Inches(0.28)
    cols = [
        ("MATTER",         tx0,                  Inches(3.75), PP_ALIGN.LEFT),
        ("JURISDICTION",   tx0 + Inches(3.85),   Inches(1.85), PP_ALIGN.LEFT),
        ("RESERVE",        tx0 + Inches(5.80),   Inches(1.40), PP_ALIGN.RIGHT),
        ("NEXT MILESTONE", tx0 + Inches(7.55),   Inches(2.15), PP_ALIGN.LEFT),
        ("STATUS",         tx0 + Inches(9.75),   Inches(1.72), PP_ALIGN.CENTER),
    ]

    hdr_y = tbl_card_y + Inches(0.46)
    add_rect(slide, MARGIN_X + Inches(0.01), hdr_y, CONTENT_W - Inches(0.02), Inches(0.32), fill=RECESSED)
    add_line(slide, MARGIN_X, hdr_y, CONTENT_W, Pt(0.75), HAIRLINE_DARK)
    add_line(slide, MARGIN_X, hdr_y + Inches(0.32), CONTENT_W, Pt(1.0), NAVY)

    for label, cx, cw, align in cols:
        add_textbox(
            slide, cx, hdr_y + Inches(0.07), cw, Inches(0.19),
            text=label, font=FONT_MONO, size=7.0, color=NAVY, bold=True, align=align, tracking=80
        )

    rows = [
        ("Apex Licensing Dispute",  "S.D.N.Y.",  "$6.2M", "Mediation Nov 12",  "IN REVIEW",     AMBER_SOFT,   AMBER,   AMBER_BDR),
        ("EU Data Transfer Audit",  "EU DPA",    "$4.8M", "Filing Oct 15",     "HIGH PRIORITY", OXBLOOD,      WHITE,   None),
        ("Supplier Warranty Claim", "Delaware",  "$3.9M", "Settlement Draft",  "ON TRACK",      NAVY_SOFT,    NAVY,    NAVY_BORDER),
        ("SEC Disclosure Inquiry",  "Federal",   "$3.5M", "No-Action Letter",  "CLEARED",       FOREST_SOFT,  FOREST,  FOREST_BDR),
    ]

    ry = hdr_y + Inches(0.32)
    row_h = Inches(0.44)
    for idx, (matter, jur, reserve, milestone, status, pbg, pfg, pbdr) in enumerate(rows):
        if idx % 2 == 1:
            add_rect(slide, MARGIN_X + Inches(0.01), ry, CONTENT_W - Inches(0.02), row_h, fill=ROW_ALT)
        if idx == 1:
            # Subtle left Oxblood marker solely for the urgent filing row
            add_line(slide, MARGIN_X, ry, Inches(0.055), row_h, OXBLOOD)

        add_textbox(slide, cols[0][1], ry + Inches(0.11), cols[0][2], Inches(0.24),
                    text=matter, font=FONT_SANS, size=10.3, color=NAVY, bold=True)
        add_textbox(slide, cols[1][1], ry + Inches(0.12), cols[1][2], Inches(0.22),
                    text=jur, font=FONT_SANS, size=9.6, color=SLATE)
        add_textbox(slide, cols[2][1], ry + Inches(0.11), cols[2][2], Inches(0.24),
                    text=reserve, font=FONT_MONO, size=9.8, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)
        add_textbox(slide, cols[3][1], ry + Inches(0.12), cols[3][2], Inches(0.22),
                    text=milestone, font=FONT_SANS, size=9.6,
                    color=OXBLOOD if idx == 1 else SLATE, bold=(idx == 1))

        # Status pill
        pill_w = Inches(1.52)
        pill_h = Inches(0.25)
        pill_x = cols[4][1] + (cols[4][2] - pill_w) / 2
        pill_y = ry + (row_h - pill_h) / 2
        add_pill(slide, pill_x, pill_y, pill_w, pill_h, status,
                 bg_color=pbg, text_color=pfg, border_color=pbdr, size=6.6, tracking=45)

        ry += row_h
        add_line(slide, MARGIN_X + Inches(0.28), ry, CONTENT_W - Inches(0.56), Pt(0.6), HAIRLINE)

    # Summary TOTAL row
    total_h = tbl_card_y + tbl_card_h - ry - Inches(0.01)
    add_rect(slide, MARGIN_X + Inches(0.01), ry, CONTENT_W - Inches(0.02), total_h, fill=NAVY_SOFT)
    add_line(slide, MARGIN_X, ry, CONTENT_W, Pt(1.0), NAVY)
    add_textbox(slide, cols[0][1], ry + Inches(0.09), cols[0][2], Inches(0.22),
                text="Total Tracked Reserve  (4 Matters)", font=FONT_SANS, size=9.6, color=NAVY, bold=True)
    add_textbox(slide, cols[1][1], ry + Inches(0.09), cols[1][2], Inches(0.22),
                text="—", font=FONT_SANS, size=9.5, color=SLATE_LIGHT)
    add_textbox(slide, cols[2][1], ry + Inches(0.08), cols[2][2], Inches(0.22),
                text="$18.4M", font=FONT_MONO, size=10.2, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)
    add_textbox(slide, cols[3][1], ry + Inches(0.09), cols[3][2], Inches(0.22),
                text="100% On Schedule", font=FONT_SANS, size=9.4, color=FOREST, bold=True)
    add_textbox(slide, cols[4][1], ry + Inches(0.10), cols[4][2], Inches(0.20),
                text="AS OF Q4 2026", font=FONT_MONO, size=6.7, color=SLATE_LIGHT, bold=True, align=PP_ALIGN.CENTER, tracking=50)

    # ── Bottom Deep Slate Navy GENERAL COUNSEL RECOMMENDATION Bar ─────────
    rec_y = Inches(5.96)
    rec_h = Inches(0.78)
    add_rect(slide, MARGIN_X, rec_y, CONTENT_W, rec_h, fill=NAVY)
    add_line(slide, MARGIN_X, rec_y, Inches(0.085), rec_h, OXBLOOD)

    add_textbox(
        slide, MARGIN_X + Inches(0.32), rec_y + Inches(0.15), Inches(5.0), Inches(0.20),
        text="GENERAL COUNSEL RECOMMENDATION",
        font=FONT_MONO, size=7.6, color=RGBColor(0xE6, 0xC2, 0xC4), bold=True, tracking=115
    )
    add_textbox(
        slide, MARGIN_X + Inches(0.32), rec_y + Inches(0.39), CONTENT_W - Inches(0.60), Inches(0.28),
        text=(
            "Authorize EU DPA filing before Oct 15, hold $6.2M through S.D.N.Y. mediation, "
            "and release the cleared $3.5M SEC reserve upon Committee approval."
        ),
        font=FONT_SANS, size=10.8, color=WHITE, bold=False, line_spacing=1.15
    )


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    build_slide_1(prs)
    build_slide_2(prs)
    build_slide_3(prs)

    prs.save(str(OUT_PPTX))
    print(f"Saved {OUT_PPTX} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
