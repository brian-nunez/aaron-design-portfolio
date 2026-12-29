#!/usr/bin/env python3
"""Build aaron-portfolio-ux.figcraft using figcraft-cli and render all 3 pages."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

OUT_DIR = Path(__file__).resolve().parent
ASSETS_DIR = OUT_DIR.parent
FIGCRAFT_CLI = "/home/brian/.local/bin/figcraft-cli"
DOC_PATH = OUT_DIR / "aaron-portfolio-ux.figcraft"

# Canvas dimensions (16:9 FigCraft presentation boards)
CW = 1600
CH = 900

# FigCraft UI Chrome Palette
BG_CANVAS = "#1E1E22"
BG_CHROME = "#18181B"
BG_CARD = "#25252B"
BG_CARD_DARK = "#1C1C21"
BORDER_CHROME = "#2E2E36"
BORDER_CARD = "#363640"
TEXT_UI = "#F1F5F9"
TEXT_UI_MUTED = "#94A3B8"
REDLINE = "#FF6B6B"
REDLINE_BG = "#3A2024"
AMBER = "#F59E0B"
AMBER_BG = "#33291A"
BLUE_FLOW = "#60A5FA"
BLUE_FLOW_BG = "#1D283A"

# Aaron Belcher Portfolio Palette (from site/index.html)
SAND = "#F2D79F"
CREAM = "#FFF7E4"
CREAM_CARD = "#FFFDF8"
INK = "#373423"
INK_MUTED = "#5B553E"
ACCENT = "#A4301B"
ACCENT_HOVER = "#892615"
BORDER = "#DFD2B6"
BORDER_STRONG = "#C9B994"
LIGHTBOX_BG = "#18160F"

# Fonts (verified installed on system)
FONT_SANS = "Adwaita Sans"
FONT_MONO = "JetBrainsMono Nerd Font"

# Slide images from live site assets
SLIDE_P1_1 = str(ASSETS_DIR / "project-1" / "slide-1.png")
SLIDE_P1_2 = str(ASSETS_DIR / "project-1" / "slide-2.png")
SLIDE_P1_3 = str(ASSETS_DIR / "project-1" / "slide-3.png")
SLIDE_P2_1 = str(ASSETS_DIR / "legal-briefing" / "slide-1.png")


def rect(
    name: str,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str | None = None,
    stroke: str | None = None,
    stroke_weight: float = 1,
    radius: float | list[float] = 0,
    opacity: float = 1.0,
    dashes: list[float] | None = None,
    stroke_sides: list[float] | None = None,
) -> dict:
    props: dict = {}
    if fill is not None:
        props["fill"] = fill
    else:
        props["fill"] = "none"
    if stroke is not None:
        props["stroke"] = stroke
        props["strokeWeight"] = stroke_weight
    if radius:
        props["cornerRadius"] = radius
    if opacity != 1.0:
        props["opacity"] = opacity
    if dashes:
        props["dashes"] = dashes
    if stroke_sides:
        props["strokeTopWeight"] = stroke_sides[0]
        props["strokeRightWeight"] = stroke_sides[1]
        props["strokeBottomWeight"] = stroke_sides[2]
        props["strokeLeftWeight"] = stroke_sides[3]
    return {
        "type": "rectangle",
        "name": name,
        "x": x,
        "y": y,
        "width": w,
        "height": h,
        "props": props,
    }


def ellipse(
    name: str,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str | None = None,
    stroke: str | None = None,
    stroke_weight: float = 1,
    opacity: float = 1.0,
) -> dict:
    props: dict = {"fill": fill if fill is not None else "none"}
    if stroke is not None:
        props["stroke"] = stroke
        props["strokeWeight"] = stroke_weight
    if opacity != 1.0:
        props["opacity"] = opacity
    return {
        "type": "ellipse",
        "name": name,
        "x": x,
        "y": y,
        "width": w,
        "height": h,
        "props": props,
    }


def vector(
    name: str,
    x: float,
    y: float,
    path: str,
    stroke: str = INK,
    stroke_weight: float = 1.2,
    fill: str = "none",
    opacity: float = 1.0,
    w: float | None = None,
    h: float | None = None,
) -> dict:
    props: dict = {
        "stroke": stroke,
        "strokeWeight": stroke_weight,
        "fill": fill,
    }
    if opacity != 1.0:
        props["opacity"] = opacity
    node: dict = {
        "type": "vector",
        "name": name,
        "x": x,
        "y": y,
        "path": path,
        "props": props,
    }
    if w is not None:
        node["width"] = w
    if h is not None:
        node["height"] = h
    return node


def text(
    name: str,
    content: str,
    x: float,
    y: float,
    size: float = 12,
    color: str = TEXT_UI,
    font: str = FONT_SANS,
    weight: int = 400,
    width: float | None = None,
    align: str = "left",
    line_height: str | float | None = None,
    letter_spacing: float | None = None,
    italic: bool = False,
    opacity: float = 1.0,
) -> dict:
    props: dict = {
        "fontFamily": font,
        "fontWeight": weight,
        "fontSize": size,
        "fill": color,
        "textAlign": align,
        "textAutoResize": "height" if width is not None else "widthAndHeight",
    }
    if line_height is not None:
        props["lineHeight"] = line_height
    if letter_spacing is not None:
        props["letterSpacing"] = letter_spacing
    if italic:
        props["fontStyle"] = "Italic"
    if opacity != 1.0:
        props["opacity"] = opacity
    node: dict = {
        "type": "text",
        "name": name,
        "x": x,
        "y": y,
        "text": content,
        "props": props,
    }
    if width is not None:
        node["width"] = width
    return node


def frame(
    name: str,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str | None = None,
    stroke: str | None = None,
    stroke_weight: float = 1,
    radius: float = 0,
    clip: bool = True,
    opacity: float = 1.0,
    children: list[dict] | None = None,
) -> dict:
    props: dict = {"clip": clip}
    if fill is not None:
        props["fill"] = fill
    else:
        props["fill"] = "none"
    if stroke is not None:
        props["stroke"] = stroke
        props["strokeWeight"] = stroke_weight
    if radius:
        props["cornerRadius"] = radius
    if opacity != 1.0:
        props["opacity"] = opacity
    node: dict = {
        "type": "frame",
        "name": name,
        "x": x,
        "y": y,
        "width": w,
        "height": h,
        "props": props,
    }
    if children:
        node["children"] = children
    return node


def canvas_header(subtitle: str, page_badge: str) -> list[dict]:
    """Top FigCraft chrome bar shared across all 3 pages."""
    return [
        rect("Header Bar", 0, 0, CW, 48, fill=BG_CHROME),
        rect("Header Hairline", 0, 47, CW, 1, fill=BORDER_CHROME),
        # Terracotta FigCraft brand diamond
        rect("Brand Mark", 28, 17, 14, 14, fill=ACCENT, radius=3),
        rect("Brand Dot", 33, 22, 4, 4, fill=CREAM, radius=2),
        text(
            "Canvas Title",
            f"FIGCRAFT  ·  AARON BELCHER PORTFOLIO  ·  {subtitle}",
            54,
            16,
            size=12,
            weight=600,
            color=TEXT_UI,
            font=FONT_MONO,
            letter_spacing=0.9,
        ),
        # Right-side badges
        rect(
            "Badge Page",
            CW - 228,
            13,
            106,
            22,
            fill=BG_CARD,
            stroke=BORDER_CARD,
            radius=4,
        ),
        text(
            "Badge Page Text",
            page_badge,
            CW - 228,
            17,
            size=10,
            weight=600,
            color=SAND,
            font=FONT_MONO,
            width=106,
            align="center",
            letter_spacing=0.8,
        ),
        rect(
            "Badge Res",
            CW - 112,
            13,
            84,
            22,
            fill=BG_CARD,
            stroke=BORDER_CARD,
            radius=4,
        ),
        text(
            "Badge Res Text",
            "1600 × 900",
            CW - 112,
            17,
            size=10,
            weight=500,
            color=TEXT_UI_MUTED,
            font=FONT_MONO,
            width=84,
            align="center",
            letter_spacing=0.4,
        ),
    ]


def artboard_label(
    name: str, left_label: str, right_label: str, x: float, y: float, w: float
) -> list[dict]:
    rw = min(460, max(120, w * 0.62))
    return [
        text(
            f"{name} Label",
            left_label,
            x,
            y,
            size=11,
            weight=600,
            color=TEXT_UI_MUTED,
            font=FONT_MONO,
            letter_spacing=0.4,
        ),
        text(
            f"{name} Spec",
            right_label,
            x + w - rw,
            y,
            size=10,
            weight=500,
            color="#6B7280",
            font=FONT_MONO,
            width=rw,
            align="right",
            letter_spacing=0.4,
        ),
    ]


def wireframe_x_box(
    name: str,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str = "#F1F3F5",
    stroke: str = "#CBD5E1",
    label: str | None = None,
) -> list[dict]:
    """Low-fi wireframe image placeholder with diagonal X strokes."""
    items = [
        rect(f"{name} Box", x, y, w, h, fill=fill, stroke=stroke, stroke_weight=1),
        vector(
            f"{name} X",
            x,
            y,
            f"M 0 0 L {w} {h} M {w} 0 L 0 {h}",
            stroke="#CBD5E1",
            stroke_weight=0.9,
        ),
    ]
    if label:
        lw = min(w - 16, max(78, len(label) * 6.5 + 16))
        lx = x + (w - lw) / 2
        ly = y + (h - 20) / 2
        items.append(
            rect(f"{name} Pill", lx, ly, lw, 20, fill="#FFFFFF", stroke=stroke, radius=3)
        )
        items.append(
            text(
                f"{name} Label",
                label,
                lx,
                ly + 4,
                size=8.5,
                weight=600,
                color="#64748B",
                font=FONT_MONO,
                width=lw,
                align="center",
            )
        )
    return items


# ---------------------------------------------------------------------------
# PAGE 1: 01 Wireframe & IA
# ---------------------------------------------------------------------------
def build_page_1() -> dict:
    children: list[dict] = []
    children.extend(
        canvas_header("01 LOW-FI WIREFRAME & IA", "PAGE 01 / 03")
    )

    # Left Desktop Artboard (960 x 748 => exact 2/3 scale of 1440px width)
    dx, dy, dw, dh = 56, 98, 960, 746
    children.extend(
        artboard_label(
            "Desktop WF",
            "Desktop 1440px · Wireframe",
            "12-Col Grid · Max 1140px",
            dx,
            dy - 22,
            dw,
        )
    )

    # Subtle redline top bracket for Max 1140px (inner 100..860 => 760px wide)
    ix0, ix1 = dx + 100, dx + 860
    children.extend([
        vector(
            "Redline MaxW Line",
            ix0,
            dy - 4,
            f"M 0 3 L 0 -1 L {ix1 - ix0} -1 L {ix1 - ix0} 3",
            stroke=REDLINE,
            stroke_weight=1,
            opacity=0.85,
        ),
        rect(
            "Redline MaxW Pill",
            dx + dw / 2 - 74,
            dy - 14,
            148,
            16,
            fill=REDLINE_BG,
            stroke=REDLINE,
            stroke_weight=0.8,
            radius=3,
        ),
        text(
            "Redline MaxW Text",
            "Max 1140px · 12-Col",
            dx + dw / 2 - 74,
            dy - 11,
            size=8.5,
            weight=600,
            color="#FCA5A5",
            font=FONT_MONO,
            width=148,
            align="center",
        ),
    ])

    wf_children: list[dict] = []

    # 12-column guide overlay inside max-width (x=100..860, width=760, gap=14 => col=(760-11*14)/12=50.5)
    col_w = (760 - 11 * 14) / 12.0
    for i in range(12):
        cx = 100 + i * (col_w + 14)
        wf_children.append(
            rect(f"Col Guide {i+1}", cx, 0, col_w, dh, fill="#EF4444", opacity=0.045)
        )

    # Header bar
    wf_children.extend([
        rect("WF Header", 0, 0, dw, 44, fill="#FFFFFF", stroke="#D5D7DC", stroke_sides=[0, 0, 1, 0]),
        rect("WF Brand Block", 100, 14, 112, 16, fill="#334155", radius=2),
        text("WF Brand Label", "Aaron Belcher", 100, 14, size=11, weight=700, color="#FFFFFF", width=112, align="center"),
        rect("WF Nav 1", 672, 17, 52, 10, fill="#CBD5E1", radius=2),
        rect("WF Nav 2", 740, 17, 42, 10, fill="#CBD5E1", radius=2),
        rect("WF Nav 3", 798, 17, 62, 10, fill="#CBD5E1", radius=2),
    ])

    # Hero split (7fr / 5fr)
    wf_children.extend([
        rect("WF Hero BG", 0, 44, dw, 198, fill="#EAECEF", stroke="#CBD5E1", stroke_sides=[0, 0, 1, 0]),
        # Left column
        text("WF H1 Label", "Hi, I'm Aaron.", 100, 74, size=28, weight=700, color="#1E293B"),
        rect("WF Role Bar", 100, 114, 196, 10, fill="#64748B", radius=2),
        rect("WF Loc Bar", 100, 130, 82, 8, fill="#94A3B8", radius=2),
        rect("WF Pitch 1", 100, 152, 370, 9, fill="#CBD5E1", radius=2),
        rect("WF Pitch 2", 100, 167, 290, 9, fill="#CBD5E1", radius=2),
        # CTA rects
        rect("WF CTA Primary", 100, 192, 128, 30, fill="#334155", radius=2),
        text("WF CTA Primary Txt", "View selected work", 100, 200, size=9.5, weight=600, color="#FFFFFF", width=128, align="center"),
        rect("WF CTA Sec 1", 238, 192, 76, 30, fill="#FFFFFF", stroke="#475569", stroke_weight=1, radius=2),
        text("WF CTA Sec 1 Txt", "Email me", 238, 200, size=9.5, weight=500, color="#334155", width=76, align="center"),
        rect("WF CTA Sec 2", 324, 192, 76, 30, fill="#FFFFFF", stroke="#475569", stroke_weight=1, radius=2),
        text("WF CTA Sec 2 Txt", "LinkedIn", 324, 200, size=9.5, weight=500, color="#334155", width=76, align="center"),
    ])
    # Right column geometric motif placeholder
    wf_children.extend(
        wireframe_x_box(
            "WF Hero Motif", 574, 70, 286, 146, fill="#F8FAFC", stroke="#94A3B8", label="SVG GEOMETRIC MOTIF"
        )
    )
    # Faint vertical split indicator inside Hero
    wf_children.append(
        rect("WF Hero Split Tag", 514, 52, 52, 14, fill="#3A2024", stroke=REDLINE, stroke_weight=0.7, radius=2)
    )
    wf_children.append(
        text("WF Hero Split Txt", "7fr / 5fr", 514, 54, size=7.5, weight=600, color="#FCA5A5", font=FONT_MONO, width=52, align="center")
    )

    # Services section
    wf_children.extend([
        text("WF Svc Eyebrow", "CAPABILITIES", 100, 266, size=8.5, weight=600, color="#64748B", font=FONT_MONO, letter_spacing=1.0),
        text("WF Svc Title", "Services", 100, 280, size=18, weight=700, color="#1E293B"),
        rect("WF Svc Rule", 100, 306, 760, 1, fill="#CBD5E1"),
    ])
    svc_titles = [
        ("01", "Executive pitch decks"),
        ("02", "Presentation systems"),
        ("03", "Editorial PDFs & editing"),
    ]
    sw = (760 - 2 * 18) / 3.0
    for idx, (num, title) in enumerate(svc_titles):
        sx = 100 + idx * (sw + 18)
        wf_children.extend([
            rect(f"WF Svc Card {idx+1}", sx, 320, sw, 82, fill="#F8FAFC", stroke="#CBD5E1", stroke_weight=1),
            rect(f"WF Svc Top {idx+1}", sx, 320, sw, 2, fill="#475569"),
            text(f"WF Svc Num {idx+1}", num, sx + 14, 332, size=8.5, weight=600, color="#64748B", font=FONT_MONO),
            text(f"WF Svc H3 {idx+1}", title, sx + 14, 347, size=11, weight=700, color="#1E293B"),
            rect(f"WF Svc L1 {idx+1}", sx + 14, 369, sw - 38, 7, fill="#CBD5E1", radius=2),
            rect(f"WF Svc L2 {idx+1}", sx + 14, 381, sw - 68, 7, fill="#E2E8F0", radius=2),
        ])

    # Selected Work section
    wf_children.extend([
        rect("WF Work BG", 0, 426, dw, 268, fill="#F8FAFC", stroke="#E2E8F0", stroke_sides=[1, 0, 0, 0]),
        text("WF Work Eyebrow", "PORTFOLIO", 100, 444, size=8.5, weight=600, color="#64748B", font=FONT_MONO, letter_spacing=1.0),
        text("WF Work Title", "Selected work", 100, 458, size=18, weight=700, color="#1E293B"),
        rect("WF Work Rule", 100, 484, 760, 1, fill="#CBD5E1"),
        # Project 1 heading & download chips
        text("WF P1 Title", "Meridian Advisory · Cross-border M&A pitch", 100, 496, size=12, weight=700, color="#334155"),
        rect("WF P1 PDF", 714, 494, 62, 20, fill="#FFFFFF", stroke="#475569", stroke_weight=0.9),
        text("WF P1 PDF Txt", "VIEW PDF", 714, 499, size=7.5, weight=600, color="#334155", font=FONT_MONO, width=62, align="center"),
        rect("WF P1 PPTX", 784, 494, 76, 20, fill="#FFFFFF", stroke="#475569", stroke_weight=0.9),
        text("WF P1 PPTX Txt", "DOWNLOAD PPTX", 784, 499, size=7.5, weight=600, color="#334155", font=FONT_MONO, width=76, align="center"),
    ])
    tw = (760 - 2 * 16) / 3.0
    th = 110
    p1_caps = [("Executive cover", "01/03"), ("Before and after", "02/03"), ("Deal roadmap", "03/03")]
    for idx, (cap, num) in enumerate(p1_caps):
        tx = 100 + idx * (tw + 16)
        wf_children.extend(
            wireframe_x_box(f"WF Thumb {idx+1}", tx, 524, tw, th, fill="#EEF1F4", stroke="#CBD5E1", label="16:9 SLIDE")
        )
        wf_children.extend([
            rect(f"WF Thumb Cap {idx+1}", tx, 524 + th, tw, 22, fill="#FFFFFF", stroke="#CBD5E1", stroke_weight=1),
            text(f"WF Thumb Txt {idx+1}", cap, tx + 10, 524 + th + 5, size=8.5, weight=500, color="#334155"),
            text(f"WF Thumb Code {idx+1}", num, tx + tw - 42, 524 + th + 6, size=8, weight=600, color="#64748B", font=FONT_MONO),
        ])

    # Project 2 teaser row
    wf_children.extend([
        text("WF P2 Title", "Vanguard LLP · Litigation & compliance briefing", 100, 668, size=11, weight=700, color="#64748B"),
        rect("WF P2 Teaser 1", 100, 686, tw, 12, fill="#E2E8F0", stroke="#CBD5E1"),
        rect("WF P2 Teaser 2", 100 + tw + 16, 686, tw, 12, fill="#E2E8F0", stroke="#CBD5E1"),
        rect("WF P2 Teaser 3", 100 + 2 * (tw + 16), 686, tw, 12, fill="#E2E8F0", stroke="#CBD5E1"),
    ])

    # Footer
    wf_children.extend([
        rect("WF Footer", 0, 694, dw, 52, fill="#262A33"),
        rect("WF Footer Title", 100, 710, 148, 10, fill="#CBD5E1", radius=2),
        rect("WF Footer Sub", 100, 725, 210, 7, fill="#64748B", radius=2),
        rect("WF Footer B1", 704, 710, 72, 22, fill="none", stroke="#94A3B8", stroke_weight=0.9),
        text("WF Footer B1T", "Email", 704, 716, size=8.5, weight=500, color="#E2E8F0", font=FONT_MONO, width=72, align="center"),
        rect("WF Footer B2", 784, 710, 76, 22, fill="none", stroke="#94A3B8", stroke_weight=0.9),
        text("WF Footer B2T", "LinkedIn", 784, 716, size=8.5, weight=500, color="#E2E8F0", font=FONT_MONO, width=76, align="center"),
    ])

    # Vertical rhythm callout inside left gutter of Desktop WF
    wf_children.extend([
        rect("WF Rhythm Line", 44, 242, 1, 24, fill=AMBER),
        rect("WF Rhythm Pill", 14, 247, 68, 15, fill=AMBER_BG, stroke=AMBER, stroke_weight=0.7, radius=2),
        text("WF Rhythm Txt", "72px rhythm", 14, 249, size=7.2, weight=600, color="#FCD34D", font=FONT_MONO, width=68, align="center"),
        rect("WF Rhythm Line2", 44, 402, 1, 24, fill=AMBER),
        rect("WF Rhythm Pill2", 14, 407, 68, 15, fill=AMBER_BG, stroke=AMBER, stroke_weight=0.7, radius=2),
        text("WF Rhythm Txt2", "72px rhythm", 14, 409, size=7.2, weight=600, color="#FCD34D", font=FONT_MONO, width=68, align="center"),
    ])

    children.append(
        frame("Desktop 1440px Wireframe", dx, dy, dw, dh, fill="#FFFFFF", stroke="#475569", stroke_weight=1, radius=4, children=wf_children)
    )

    # Bottom redline note under Desktop WF
    children.append(
        text(
            "WF Footer Note",
            "↳  Click any 16:9 slide card to open fullscreen Lightbox Modal (see Page 03)",
            dx,
            dy + dh + 10,
            size=9.5,
            weight=500,
            color="#94A3B8",
            font=FONT_MONO,
        )
    )

    # Right Column: Mobile 390px Wireframe
    mx, my, mw, mh = 1054, 98, 250, 536
    children.extend(
        artboard_label("Mobile WF", "Mobile 390px", "≤ 600px", mx, my - 22, mw)
    )
    mwf: list[dict] = [
        rect("MWF Header", 0, 0, mw, 50, fill="#FFFFFF", stroke="#D5D7DC", stroke_sides=[0, 0, 1, 0]),
        text("MWF Brand", "Aaron Belcher", 16, 10, size=11, weight=700, color="#1E293B"),
        rect("MWF Nav1", 16, 31, 38, 7, fill="#94A3B8", radius=2),
        rect("MWF Nav2", 62, 31, 28, 7, fill="#94A3B8", radius=2),
        rect("MWF Nav3", 98, 31, 38, 7, fill="#94A3B8", radius=2),
        # Hero stacked (1-col, motif hidden)
        rect("MWF Hero BG", 0, 50, mw, 166, fill="#EAECEF", stroke="#CBD5E1", stroke_sides=[0, 0, 1, 0]),
        text("MWF H1", "Hi, I'm Aaron.", 16, 66, size=18, weight=700, color="#1E293B"),
        rect("MWF Role", 16, 94, 146, 8, fill="#64748B", radius=2),
        rect("MWF Pitch1", 16, 110, 214, 7, fill="#CBD5E1", radius=2),
        rect("MWF Pitch2", 16, 122, 168, 7, fill="#CBD5E1", radius=2),
        rect("MWF CTA1", 16, 140, 218, 28, fill="#334155", radius=2),
        text("MWF CTA1T", "View selected work", 16, 148, size=8.5, weight=600, color="#FFFFFF", width=218, align="center"),
        rect("MWF CTA2", 16, 174, 105, 26, fill="#FFFFFF", stroke="#475569", stroke_weight=0.9, radius=2),
        text("MWF CTA2T", "Email me", 16, 181, size=8.5, weight=500, color="#334155", width=105, align="center"),
        rect("MWF CTA3", 129, 174, 105, 26, fill="#FFFFFF", stroke="#475569", stroke_weight=0.9, radius=2),
        text("MWF CTA3T", "LinkedIn", 129, 181, size=8.5, weight=500, color="#334155", width=105, align="center"),
        # Services stacked
        text("MWF Svc Label", "SERVICES · 1-COL", 16, 230, size=8, weight=600, color="#64748B", font=FONT_MONO),
        rect("MWF Svc1", 16, 246, 218, 52, fill="#F8FAFC", stroke="#CBD5E1"),
        rect("MWF Svc1 Top", 16, 246, 218, 2, fill="#475569"),
        text("MWF Svc1T", "01 · Executive pitch decks", 26, 256, size=9.5, weight=700, color="#1E293B"),
        rect("MWF Svc1L", 26, 274, 176, 6, fill="#CBD5E1", radius=2),
        rect("MWF Svc1L2", 26, 285, 130, 6, fill="#E2E8F0", radius=2),
        # Work stacked
        text("MWF Work Label", "SELECTED WORK", 16, 316, size=8, weight=600, color="#64748B", font=FONT_MONO),
    ]
    mwf.extend(
        wireframe_x_box("MWF Slide1", 16, 332, 218, 122, fill="#EEF1F4", stroke="#CBD5E1", label="16:9 SLIDE · TAP")
    )
    mwf.extend([
        rect("MWF SlideCap", 16, 454, 218, 22, fill="#FFFFFF", stroke="#CBD5E1"),
        text("MWF SlideCapT", "Executive cover", 24, 459, size=8, weight=500, color="#334155"),
        text("MWF SlideCapC", "01/03", 196, 460, size=7.5, weight=600, color="#64748B", font=FONT_MONO),
        # Footer
        rect("MWF Footer", 0, 492, mw, 44, fill="#262A33"),
        rect("MWF FootL", 16, 508, 108, 8, fill="#94A3B8", radius=2),
        rect("MWF FootB", 166, 503, 68, 20, fill="none", stroke="#94A3B8", stroke_weight=0.8),
        text("MWF FootBT", "Contact", 166, 508, size=8, weight=500, color="#E2E8F0", font=FONT_MONO, width=68, align="center"),
    ])
    children.append(
        frame("Mobile 390px Wireframe", mx, my, mw, mh, fill="#FFFFFF", stroke="#475569", stroke_weight=1.2, radius=14, children=mwf)
    )

    # Responsive Rules Inspector Card beside Mobile WF
    rx, ry, rw, rh = 1322, 98, 222, 536
    rules_children: list[dict] = [
        text("RR Eyebrow", "RESPONSIVE SPECS", 18, 18, size=9, weight=600, color=SAND, font=FONT_MONO, letter_spacing=0.9),
        text("RR Title", "Breakpoint Rules", 18, 36, size=14, weight=700, color=TEXT_UI),
        rect("RR Rule", 18, 60, rw - 36, 1, fill=BORDER_CARD),
    ]
    bps = [
        ("> 900px · Desktop", "3-col Services & Work\n7fr / 5fr Hero split\nSVG motif visible", "#38BDF8"),
        ("≤ 900px · Tablet", "2-col Services & Work\n1-col Hero stack\nSVG motif hidden", AMBER),
        ("≤ 600px · Mobile", "1-col full stack\n42px min touch height\nHeader wraps cleanly", "#4ADE80"),
        ("Modal · Lightbox", "rgba(24,22,15,0.92)\nPrev / Next / Close\nArrow keys & swipe", "#F87171"),
    ]
    by = 78
    for title, desc, dot_col in bps:
        rules_children.extend([
            rect(f"BP Card {title}", 16, by, rw - 32, 92, fill=BG_CARD_DARK, stroke=BORDER_CARD, radius=6),
            ellipse(f"BP Dot {title}", 28, by + 16, 7, 7, fill=dot_col),
            text(f"BP Title {title}", title, 42, by + 13, size=10, weight=700, color=TEXT_UI, font=FONT_MONO),
            text(f"BP Desc {title}", desc, 28, by + 35, size=10, weight=400, color=TEXT_UI_MUTED, width=rw - 56, line_height="145%"),
        ])
        by += 108

    children.append(
        frame("Responsive Rules Card", rx, ry, rw, rh, fill=BG_CARD, stroke=BORDER_CARD, radius=8, children=rules_children)
    )

    # Bottom Right: INFORMATION ARCHITECTURE Flow Strip
    ix, iy, iw, ih = 1054, 666, 490, 178
    ia_children: list[dict] = [
        text("IA Eyebrow", "INFORMATION ARCHITECTURE  ·  USER FLOW", 18, 16, size=9, weight=600, color=SAND, font=FONT_MONO, letter_spacing=0.9),
        rect("IA Rule", 18, 36, iw - 36, 1, fill=BORDER_CARD),
    ]
    flow_nodes = [
        (18, 54, 96, 48, "Hero", "Value & CTAs", SAND, "#2E2718"),
        (136, 54, 96, 48, "Services", "3 capabilities", "#93C5FD", BLUE_FLOW_BG),
        (254, 54, 102, 48, "Selected Work", "3 decks · 9 slides", "#CBD5E1", "#2D323C"),
        (378, 54, 94, 48, "Lightbox", "Prev / Next / Esc", "#FCA5A5", REDLINE_BG),
    ]
    for fx, fy, fw, fh, title, sub, stroke_c, fill_c in flow_nodes:
        ia_children.extend([
            rect(f"IA {title}", fx, fy, fw, fh, fill=fill_c, stroke=stroke_c, stroke_weight=1, radius=5),
            text(f"IA {title} T", title, fx, fy + 10, size=10.5, weight=700, color=TEXT_UI, width=fw, align="center"),
            text(f"IA {title} S", sub, fx, fy + 27, size=7.8, weight=500, color=TEXT_UI_MUTED, font=FONT_MONO, width=fw, align="center"),
        ])
    # Horizontal arrows between main nodes
    for ax in (114, 232, 356):
        ia_children.append(
            vector(f"IA Arrow {ax}", ax + 2, 78, "M 0 0 L 18 0 M 13 -4 L 18 0 L 13 4", stroke=TEXT_UI_MUTED, stroke_weight=1.3)
        )

    # Secondary action branch row
    ia_children.extend([
        vector("IA Branch 1", 66, 102, "M 0 0 L 0 37 L 16 37", stroke=SAND, stroke_weight=1.1),
        rect("IA Contact", 84, 120, 174, 38, fill=BG_CARD_DARK, stroke=SAND, stroke_weight=0.9, radius=5),
        text("IA Contact T", "Contact · Email / LinkedIn", 84, 132, size=9.2, weight=600, color=SAND, font=FONT_MONO, width=174, align="center"),
        vector("IA Branch 2", 305, 102, "M 0 0 L 0 16 M -4 11 L 0 16 L 4 11", stroke="#94A3B8", stroke_weight=1.1),
        rect("IA DL", 276, 120, 196, 38, fill=BG_CARD_DARK, stroke="#64748B", stroke_weight=0.9, radius=5),
        text("IA DL T", "Direct Download · PDF / PPTX", 276, 132, size=9.2, weight=600, color=TEXT_UI, font=FONT_MONO, width=196, align="center"),
    ])

    children.append(
        frame("Information Architecture Flow", ix, iy, iw, ih, fill=BG_CARD, stroke=BORDER_CARD, radius=8, children=ia_children)
    )

    return frame("Page 1 Canvas", 0, 0, CW, CH, fill=BG_CANVAS, clip=True, children=children)


# ---------------------------------------------------------------------------
# PAGE 2: 02 High-Fi Mockup
# ---------------------------------------------------------------------------
def build_page_2() -> dict:
    children: list[dict] = []
    children.extend(
        canvas_header("02 HIGH-FI MOCKUP & TOKENS", "PAGE 02 / 03")
    )

    # Left Desktop High-Fi Artboard (960 x 750)
    dx, dy, dw, dh = 56, 98, 960, 750
    children.extend(
        artboard_label(
            "Desktop HiFi",
            "Desktop High-Fi · 1440px",
            "Palette: #F2D79F · #FFF7E4 · #373423 · #A4301B",
            dx,
            dy - 22,
            dw,
        )
    )

    hf: list[dict] = []

    # Sticky Header
    hf.extend([
        rect("HF Header", 0, 0, dw, 44, fill=CREAM, stroke=BORDER, stroke_sides=[0, 0, 1, 0]),
        text("HF Brand", "Aaron Belcher", 76, 12, size=15, weight=700, color=INK),
        text("HF Nav 1", "Services", 704, 15, size=10.5, weight=500, color=INK_MUTED),
        text("HF Nav 2", "Work", 772, 15, size=10.5, weight=500, color=INK_MUTED),
        text("HF Nav 3", "Contact", 826, 15, size=10.5, weight=500, color=INK_MUTED),
    ])

    # Hero Section (#F2D79F Warm Sand)
    hf.extend([
        rect("HF Hero BG", 0, 44, dw, 236, fill=SAND, stroke=BORDER_STRONG, stroke_sides=[0, 0, 1, 0]),
        text("HF H1", "Hi, I'm Aaron.", 76, 80, size=44, weight=700, color=INK, letter_spacing=-0.9),
        text("HF Role", "SENIOR PRESENTATION DESIGNER", 76, 134, size=10.5, weight=700, color=INK, letter_spacing=1.0),
        text("HF Location", "Phoenix, AZ", 76, 151, size=11.5, weight=400, color=INK_MUTED, italic=True),
        text(
            "HF Pitch",
            "I turn dense business and legal material into clear\nPowerPoint decks and PDF documents.",
            76,
            176,
            size=13,
            weight=400,
            color=INK,
            width=450,
            line_height="148%",
        ),
        # CTA Buttons
        rect("HF Btn Primary", 76, 224, 150, 34, fill=ACCENT, stroke=ACCENT, stroke_weight=1),
        text("HF Btn Primary Txt", "View selected work", 76, 234, size=10.5, weight=600, color="#FFFFFF", width=150, align="center"),
        rect("HF Btn Sec 1", 236, 224, 92, 34, fill="none", stroke=INK, stroke_weight=1),
        text("HF Btn Sec 1 Txt", "Email me", 236, 234, size=10.5, weight=600, color=INK, width=92, align="center"),
        rect("HF Btn Sec 2", 338, 224, 92, 34, fill="none", stroke=INK, stroke_weight=1),
        text("HF Btn Sec 2 Txt", "LinkedIn", 338, 234, size=10.5, weight=600, color=INK, width=92, align="center"),
    ])

    # Hero geometric line-art SVG motif (exact coordinates relative to origin 0,0 inside Hero band y=44..280)
    mx, my, s = 594, 62, 0.68
    motif_path_ink = (
        f"M 0 0 L {380*s:.1f} 0 "
        f"M {55*s:.1f} {152*s:.1f} L {165*s:.1f} {67*s:.1f} L {165*s:.1f} {217*s:.1f} L {55*s:.1f} {282*s:.1f} Z "
        f"M {165*s:.1f} {152*s:.1f} L {275*s:.1f} {67*s:.1f} L {275*s:.1f} {217*s:.1f} L {165*s:.1f} {282*s:.1f} Z "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {87*s:.1f} "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {112*s:.1f} "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {137*s:.1f} "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {162*s:.1f} "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {187*s:.1f} "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {212*s:.1f} "
        f"M {165*s:.1f} {282*s:.1f} L {380*s:.1f} {237*s:.1f}"
    )
    hf.extend([
        vector("HF Hero Motif Lines", mx, my, motif_path_ink, stroke=INK, stroke_weight=1.15),
        vector(
            "HF Hero Motif Accent",
            mx,
            my + 282 * s,
            f"M 0 0 L {380*s:.1f} 0",
            stroke=ACCENT,
            stroke_weight=2.2,
        ),
    ])

    # Services Section (#FFF7E4 Warm Cream)
    hf.extend([
        text("HF Svc Eyebrow", "CAPABILITIES", 76, 300, size=8.5, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=1.2),
        text("HF Svc Title", "Services", 76, 314, size=22, weight=700, color=INK),
        rect("HF Svc Rule", 76, 344, 808, 1, fill=BORDER_STRONG),
    ])
    services_data = [
        ("01", "Executive pitch decks", "I build PowerPoint decks that executives can scan in five seconds."),
        ("02", "Presentation systems", "I build reusable slide masters and layout rules so teams stay on grid."),
        ("03", "Editorial PDFs & editing", "I format client reports for standalone reading and edit every page."),
    ]
    sw = (808 - 2 * 18) / 3.0
    for idx, (num, title, desc) in enumerate(services_data):
        sx = 76 + idx * (sw + 18)
        hf.extend([
            rect(f"HF Svc Card {idx+1}", sx, 358, sw, 98, fill=CREAM_CARD, stroke=BORDER, stroke_weight=1),
            rect(f"HF Svc Top {idx+1}", sx, 358, sw, 2, fill=INK),
            text(f"HF Svc Num {idx+1}", num, sx + 18, 372, size=8.5, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=1.0),
            text(f"HF Svc H3 {idx+1}", title, sx + 18, 388, size=12.5, weight=700, color=INK),
            text(f"HF Svc P {idx+1}", desc, sx + 18, 410, size=9.8, weight=400, color=INK_MUTED, width=sw - 36, line_height="142%"),
        ])

    # Selected Work Section (#FFFDF8 Cream Card)
    hf.extend([
        rect("HF Work BG", 0, 476, dw, 232, fill=CREAM_CARD, stroke=BORDER, stroke_sides=[1, 0, 0, 0]),
        text("HF Work Eyebrow", "PORTFOLIO", 76, 492, size=8.5, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=1.2),
        text("HF Work Title", "Selected work", 76, 505, size=20, weight=700, color=INK),
        rect("HF Work Rule", 76, 532, 808, 1, fill=BORDER_STRONG),
        text("HF P1 Heading", "Meridian Advisory cross-border M&A pitch", 76, 542, size=13, weight=700, color=INK),
        rect("HF P1 PDF", 698, 540, 74, 22, fill="none", stroke=INK, stroke_weight=0.9),
        text("HF P1 PDF Txt", "VIEW PDF", 698, 546, size=7.5, weight=600, color=INK, font=FONT_MONO, width=74, align="center"),
        rect("HF P1 PPTX", 780, 540, 104, 22, fill="none", stroke=INK, stroke_weight=0.9),
        text("HF P1 PPTX Txt", "DOWNLOAD PPTX", 780, 546, size=7.5, weight=600, color=INK, font=FONT_MONO, width=104, align="center"),
    ])

    # Placeholder frames for the 3 embedded real slides (images placed in pass 2!)
    tw = (808 - 2 * 16) / 3.0
    th = 104
    hf_caps = [("Executive cover", "01 / 03"), ("Before and after", "02 / 03"), ("Deal roadmap", "03 / 03")]
    for idx, (cap, num) in enumerate(hf_caps):
        tx = 76 + idx * (tw + 16)
        hf.extend([
            rect(f"HF Slide Frame {idx+1}", tx, 570, tw, th, fill="#FFFFFF", stroke=BORDER, stroke_weight=1),
            rect(f"HF Slide Cap {idx+1}", tx, 570 + th, tw, 24, fill=CREAM, stroke=BORDER, stroke_weight=1),
            text(f"HF Slide Txt {idx+1}", cap, tx + 10, 570 + th + 6, size=8.8, weight=500, color=INK),
            text(f"HF Slide Num {idx+1}", num, tx + tw - 48, 570 + th + 6, size=8, weight=600, color=ACCENT, font=FONT_MONO),
        ])

    # Footer strip (#373423 Olive Charcoal)
    hf.extend([
        rect("HF Footer", 0, 708, dw, 42, fill=INK),
        text("HF Footer Title", "Available for select engagements", 76, 721, size=12, weight=700, color=CREAM),
        text("HF Footer Sub", "Phoenix, AZ  ·  Remote worldwide", 290, 723, size=10, weight=400, color=SAND),
        rect("HF Footer B1", 672, 718, 128, 22, fill="none", stroke="#8E8970", stroke_weight=0.9),
        text("HF Footer B1T", "an.belcher74@gmail.com", 672, 723, size=7.8, weight=500, color=CREAM, font=FONT_MONO, width=128, align="center"),
        rect("HF Footer B2", 808, 718, 76, 22, fill="none", stroke="#8E8970", stroke_weight=0.9),
        text("HF Footer B2T", "LinkedIn", 808, 723, size=8, weight=500, color=CREAM, font=FONT_MONO, width=76, align="center"),
    ])

    children.append(
        frame("Desktop High-Fi 1440px", dx, dy, dw, dh, fill=CREAM, stroke=BORDER_STRONG, stroke_weight=1, radius=4, children=hf)
    )

    # Right Panel: Component & Token Kit
    kx, ky, kw, kh = 1048, 98, 496, 750
    children.extend(
        artboard_label("Token Kit", "Component & Token Kit", "Design System v1", kx, ky - 22, kw)
    )

    tk: list[dict] = [
        # 1. Color Palette Section
        text("TK Colors Eyebrow", "01  ·  COLOR TOKENS", 24, 20, size=9, weight=600, color=SAND, font=FONT_MONO, letter_spacing=1.0),
        rect("TK Colors Rule", 24, 40, kw - 48, 1, fill=BORDER_CARD),
    ]
    swatches = [
        (24, 54, SAND, "Warm Sand", "#F2D79F", "Hero & feature bg"),
        (256, 54, CREAM, "Warm Cream", "#FFF7E4", "Primary canvas"),
        (24, 150, INK, "Olive Charcoal", "#373423", "Primary ink & footer"),
        (256, 150, ACCENT, "Deep Terracotta", "#A4301B", "Primary CTA & accent"),
    ]
    for sx, sy, col, name, hex_code, role in swatches:
        tk.extend([
            rect(f"Swatch Card {name}", sx, sy, 216, 84, fill=BG_CARD_DARK, stroke=BORDER_CARD, radius=6),
            rect(f"Swatch Chip {name}", sx + 10, sy + 10, 64, 64, fill=col, stroke="#4A4A55", stroke_weight=0.8, radius=5),
            text(f"Swatch Name {name}", name, sx + 86, sy + 16, size=11.5, weight=700, color=TEXT_UI),
            text(f"Swatch Hex {name}", hex_code, sx + 86, sy + 36, size=10.5, weight=600, color=SAND, font=FONT_MONO),
            text(f"Swatch Role {name}", role, sx + 86, sy + 56, size=9.2, weight=400, color=TEXT_UI_MUTED),
        ])

    # Supporting Neutral Tokens compact row
    neutrals = [
        (CREAM_CARD, "Card", "#FFFDF8"),
        (INK_MUTED, "Muted", "#5B553E"),
        (BORDER, "Border", "#DFD2B6"),
        (BORDER_STRONG, "Rule", "#C9B994"),
    ]
    for idx, (col, lbl, hx) in enumerate(neutrals):
        nx = 24 + idx * 114
        tk.extend([
            rect(f"Neutral {lbl}", nx, 246, 104, 34, fill=BG_CARD_DARK, stroke=BORDER_CARD, radius=4),
            rect(f"Neutral Chip {lbl}", nx + 8, 254, 18, 18, fill=col, stroke="#52525E", stroke_weight=0.7, radius=3),
            text(f"Neutral Hex {lbl}", hx, nx + 33, 252, size=8.5, weight=600, color=TEXT_UI, font=FONT_MONO),
            text(f"Neutral Lbl {lbl}", lbl, nx + 33, 265, size=7.8, weight=400, color=TEXT_UI_MUTED),
        ])

    # 2. Typography Scale Specimen
    tk.extend([
        text("TK Type Eyebrow", "02  ·  TYPOGRAPHY SCALE", 24, 304, size=9, weight=600, color=SAND, font=FONT_MONO, letter_spacing=1.0),
        rect("TK Type Rule", 24, 324, kw - 48, 1, fill=BORDER_CARD),
        rect("TK Type Box", 24, 338, kw - 48, 186, fill=CREAM, stroke=BORDER_STRONG, radius=6),
        text("TS H1 Meta", "DISPLAY / H1  ·  PLUS JAKARTA SANS 700  ·  4.3rem", 40, 352, size=7.8, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=0.6),
        text("TS H1 Sample", "Hi, I'm Aaron.", 40, 366, size=27, weight=700, color=INK, letter_spacing=-0.5),
        rect("TS Div 1", 40, 404, kw - 80, 1, fill=BORDER),
        text("TS H2 Meta", "SECTION / H2  ·  PLUS JAKARTA SANS 700  ·  2.4rem", 40, 412, size=7.8, weight=600, color=INK_MUTED, font=FONT_MONO, letter_spacing=0.6),
        text("TS H2 Sample", "Selected work & capabilities", 40, 426, size=17, weight=700, color=INK),
        rect("TS Div 2", 40, 454, kw - 80, 1, fill=BORDER),
        text("TS Body Meta", "BODY  ·  DM SANS 400  ·  1.12rem / 1.55", 40, 462, size=7.8, weight=600, color=INK_MUTED, font=FONT_MONO, letter_spacing=0.6),
        text("TS Body Sample", "Clear PowerPoint decks executives can scan in five seconds.", 40, 476, size=11.5, weight=400, color=INK),
        text("TS Mono Sample", "CAPABILITIES  ·  VIEW PDF  ·  01 / 03   [JetBrains Mono]", 40, 499, size=9.2, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=0.6),
    ])

    # 3. Component States
    tk.extend([
        text("TK Comp Eyebrow", "03  ·  COMPONENT STATES", 24, 548, size=9, weight=600, color=SAND, font=FONT_MONO, letter_spacing=1.0),
        rect("TK Comp Rule", 24, 568, kw - 48, 1, fill=BORDER_CARD),
        # White/Cream preview tray
        rect("TK Comp Tray", 24, 582, kw - 48, 146, fill=SAND, stroke=BORDER_STRONG, radius=6),
        # Row 1: Primary Button states
        text("TK Row 1 Lbl", "PRIMARY", 40, 601, size=7.8, weight=600, color=INK_MUTED, font=FONT_MONO),
        rect("TK P Default", 104, 594, 108, 28, fill=ACCENT),
        text("TK P DefaultT", "Default", 104, 602, size=9.5, weight=600, color="#FFFFFF", width=108, align="center"),
        rect("TK P Hover", 224, 594, 108, 28, fill=ACCENT_HOVER),
        text("TK P HoverT", "Hover", 224, 602, size=9.5, weight=600, color="#FFFFFF", width=108, align="center"),
        rect("TK P Focus", 344, 594, 108, 28, fill=ACCENT, stroke=INK, stroke_weight=2),
        text("TK P FocusT", "Focus", 344, 602, size=9.5, weight=600, color="#FFFFFF", width=108, align="center"),
        # Row 2: Secondary Button states
        text("TK Row 2 Lbl", "OUTLINE", 40, 641, size=7.8, weight=600, color=INK_MUTED, font=FONT_MONO),
        rect("TK S Default", 104, 634, 108, 28, fill="none", stroke=INK, stroke_weight=1),
        text("TK S DefaultT", "Email me", 104, 642, size=9.5, weight=600, color=INK, width=108, align="center"),
        rect("TK S Hover", 224, 634, 108, 28, fill=INK),
        text("TK S HoverT", "Hover Fill", 224, 642, size=9.5, weight=600, color=CREAM, width=108, align="center"),
        rect("TK DL Chip", 344, 634, 108, 28, fill=CREAM_CARD, stroke=INK, stroke_weight=1),
        text("TK DL ChipT", "VIEW PDF", 344, 643, size=8.5, weight=600, color=INK, font=FONT_MONO, width=108, align="center"),
        # Row 3: Mini Service Card Anatomy
        rect("TK Mini Card", 40, 676, 412, 38, fill=CREAM_CARD, stroke=BORDER),
        rect("TK Mini Card Top", 40, 676, 412, 2, fill=INK),
        text("TK Mini Card N", "01", 54, 689, size=8.5, weight=600, color=ACCENT, font=FONT_MONO),
        text("TK Mini Card T", "Service Card  ·  2px #373423 top rule  ·  1px #DFD2B6 border", 80, 689, size=9.2, weight=600, color=INK),
    ])

    children.append(
        frame("Component and Token Kit", kx, ky, kw, kh, fill=BG_CARD, stroke=BORDER_CARD, radius=8, children=tk)
    )

    return frame("Page 2 Canvas", 0, 0, CW, CH, fill=BG_CANVAS, clip=True, children=children)


# ---------------------------------------------------------------------------
# PAGE 3: 03 Responsive & Lightbox
# ---------------------------------------------------------------------------
def build_page_3() -> dict:
    children: list[dict] = []
    children.extend(
        canvas_header("03 RESPONSIVE & INTERACTION FLOW", "PAGE 03 / 03")
    )

    # Left Artboard: Mobile High-Fi 390px inside crisp device bezel
    px, py, pw, ph = 60, 98, 314, 746
    children.extend(
        artboard_label("Mobile HiFi", "Mobile High-Fi · 390px", "Touch-Ready", px, py - 22, pw)
    )

    scr_w, scr_h = 294, 726
    mob: list[dict] = [
        # Header
        rect("MH Header", 0, 0, scr_w, 56, fill=CREAM, stroke=BORDER, stroke_sides=[0, 0, 1, 0]),
        text("MH Brand", "Aaron Belcher", 18, 10, size=14, weight=700, color=INK),
        text("MH Nav", "Services    Work    Contact", 18, 33, size=9.5, weight=500, color=INK_MUTED),
        # Hero
        rect("MH Hero BG", 0, 56, scr_w, 250, fill=SAND, stroke=BORDER_STRONG, stroke_sides=[0, 0, 1, 0]),
        text("MH H1", "Hi, I'm Aaron.", 18, 76, size=27, weight=700, color=INK, letter_spacing=-0.5),
        text("MH Role", "SENIOR PRESENTATION DESIGNER", 18, 112, size=8.5, weight=700, color=INK, letter_spacing=0.8),
        text("MH Loc", "Phoenix, AZ", 18, 126, size=9.5, weight=400, color=INK_MUTED, italic=True),
        text(
            "MH Pitch",
            "I turn dense business and legal material into clear PowerPoint decks and PDF documents.",
            18,
            148,
            size=10.5,
            weight=400,
            color=INK,
            width=scr_w - 36,
            line_height="145%",
        ),
        # Full-width touch-friendly CTA stack (42px equivalent)
        rect("MH CTA1", 18, 206, scr_w - 36, 36, fill=ACCENT),
        text("MH CTA1T", "View selected work", 18, 217, size=10, weight=600, color="#FFFFFF", width=scr_w - 36, align="center"),
        rect("MH CTA2", 18, 250, 124, 34, fill="none", stroke=INK, stroke_weight=1),
        text("MH CTA2T", "Email me", 18, 260, size=9.5, weight=600, color=INK, width=124, align="center"),
        rect("MH CTA3", 152, 250, 124, 34, fill="none", stroke=INK, stroke_weight=1),
        text("MH CTA3T", "LinkedIn", 152, 260, size=9.5, weight=600, color=INK, width=124, align="center"),
        # Services stack
        text("MH Svc Eyebrow", "CAPABILITIES", 18, 322, size=7.8, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=1.0),
        text("MH Svc Title", "Services", 18, 334, size=16, weight=700, color=INK),
        rect("MH Svc Card1", 18, 360, scr_w - 36, 72, fill=CREAM_CARD, stroke=BORDER),
        rect("MH Svc Top1", 18, 360, scr_w - 36, 2, fill=INK),
        text("MH Svc N1", "01", 30, 372, size=7.8, weight=600, color=ACCENT, font=FONT_MONO),
        text("MH Svc T1", "Executive pitch decks", 30, 384, size=11, weight=700, color=INK),
        text("MH Svc P1", "Decks executives scan in five seconds.", 30, 404, size=9.2, weight=400, color=INK_MUTED),
        # Selected Work stacked
        rect("MH Work BG", 0, 448, scr_w, 224, fill=CREAM_CARD, stroke=BORDER, stroke_sides=[1, 0, 0, 0]),
        text("MH Work Eyebrow", "PORTFOLIO", 18, 464, size=7.8, weight=600, color=ACCENT, font=FONT_MONO, letter_spacing=1.0),
        text("MH Work Title", "Selected work", 18, 476, size=16, weight=700, color=INK),
        # Slide preview placeholder (image placed in pass 2!)
        rect("MH Slide Frame", 18, 504, scr_w - 36, 130, fill="#FFFFFF", stroke=BORDER),
        rect("MH Slide Cap", 18, 634, scr_w - 36, 24, fill=CREAM, stroke=BORDER),
        text("MH Slide Txt", "Meridian Advisory · Cover", 28, 640, size=8.5, weight=500, color=INK),
        text("MH Slide Num", "01/03", scr_w - 58, 640, size=7.8, weight=600, color=ACCENT, font=FONT_MONO),
        # Footer
        rect("MH Footer", 0, 672, scr_w, 54, fill=INK),
        text("MH Foot T", "Aaron Belcher", 18, 684, size=10.5, weight=700, color=CREAM),
        text("MH Foot Sub", "Phoenix, AZ", 18, 701, size=8.5, weight=400, color=SAND),
        rect("MH Foot B1", 164, 686, 52, 24, fill="none", stroke="#8E8970", stroke_weight=0.8),
        text("MH Foot B1T", "Email", 164, 693, size=8, weight=500, color=CREAM, font=FONT_MONO, width=52, align="center"),
        rect("MH Foot B2", 222, 686, 54, 24, fill="none", stroke="#8E8970", stroke_weight=0.8),
        text("MH Foot B2T", "In", 222, 693, size=8, weight=500, color=CREAM, font=FONT_MONO, width=54, align="center"),
    ]

    phone_children: list[dict] = [
        # Subtle top speaker notch bar
        frame("Mobile Screen 390px", 10, 10, scr_w, scr_h, fill=CREAM, stroke="#2A2A32", radius=16, children=mob),
        rect("Phone Speaker", pw / 2 - 28, 16, 56, 5, fill="#1E1E24", radius=3),
    ]
    children.append(
        frame("Mobile Device Frame", px, py, pw, ph, fill="#121216", stroke="#3F3F4A", stroke_weight=1.5, radius=24, children=phone_children)
    )

    # Right Artboard: Lightbox Modal State · Desktop
    lx, ly, lw, lh = 414, 98, 1130, 746
    children.extend(
        artboard_label(
            "Lightbox Modal",
            "Lightbox Modal State · Desktop",
            "Overlay rgba(24, 22, 15, 0.92)  ·  Keyboard + Touch Swipe",
            lx,
            ly - 22,
            lw,
        )
    )

    lb: list[dict] = [
        # Faint dimmed page skeleton behind the modal overlay
        rect("LB Ghost Header", 0, 0, lw, 44, fill=CREAM, opacity=0.045),
        rect("LB Ghost Hero", 0, 44, lw, 200, fill=SAND, opacity=0.04),
        rect("LB Ghost Card1", 80, 280, 300, 160, fill=CREAM, opacity=0.03),
        rect("LB Ghost Card2", 415, 280, 300, 160, fill=CREAM, opacity=0.03),
        rect("LB Ghost Card3", 750, 280, 300, 160, fill=CREAM, opacity=0.03),
        # Modal header status strip
        rect("LB Active Pill", 105, 24, 128, 22, fill=ACCENT, radius=3),
        text("LB Active Txt", "LIGHTBOX ACTIVE", 105, 29, size=8.5, weight=700, color="#FFFFFF", font=FONT_MONO, width=128, align="center", letter_spacing=0.8),
        text("LB Breadcrumb", "Selected Work  /  Meridian Advisory  /  Slide 02 of 03", 248, 29, size=9.8, weight=500, color=SAND, font=FONT_MONO),
        text("LB Esc Hint", "ESC TO CLOSE", lw - 215, 29, size=9, weight=500, color="#9C9580", font=FONT_MONO, width=110, align="right", letter_spacing=0.6),
        # Main 16:9 Slide Preview Container (image placed inside in pass 2!)
        rect("LB Slide Outer", 105, 62, 920, 517, fill="#242118", stroke="#6B6552", stroke_weight=1),
        # Subtle side navigation chevrons on viewport edges
        ellipse("LB Edge Prev", 34, 300, 44, 44, fill="#27241A", stroke="#6B6552", stroke_weight=1, opacity=0.9),
        text("LB Edge Prev Icon", "‹", 34, 304, size=24, weight=400, color=CREAM, width=44, align="center"),
        ellipse("LB Edge Next", lw - 78, 300, 44, 44, fill="#27241A", stroke="#6B6552", stroke_weight=1, opacity=0.9),
        text("LB Edge Next Icon", "›", lw - 78, 304, size=24, weight=400, color=CREAM, width=44, align="center"),
        # Caption & Control Bar
        text("LB Caption", "Meridian Advisory, before and after", 105, 600, size=12.5, weight=600, color=CREAM, font=FONT_MONO),
        text("LB Slide Index", "02 / 03", 412, 601, size=11, weight=600, color=SAND, font=FONT_MONO),
        # Buttons: Previous, Next, Close
        rect("LB Btn Prev", 706, 592, 114, 32, fill="none", stroke="#8E8970", stroke_weight=1),
        text("LB Btn Prev Txt", "← Previous", 706, 601, size=9.8, weight=600, color=CREAM, font=FONT_MONO, width=114, align="center"),
        rect("LB Btn Next", 830, 592, 94, 32, fill="none", stroke="#8E8970", stroke_weight=1),
        text("LB Btn Next Txt", "Next →", 830, 601, size=9.8, weight=600, color=CREAM, font=FONT_MONO, width=94, align="center"),
        rect("LB Btn Close", 934, 592, 91, 32, fill=ACCENT),
        text("LB Btn Close Txt", "Close ×", 934, 601, size=9.8, weight=600, color="#FFFFFF", font=FONT_MONO, width=91, align="center"),
    ]

    # 9 Dot indicators (3 projects x 3 slides = 9 total in site/index.html)
    dots_w = 9 * 10 + 8 * 10
    dots_x0 = 105 + (920 - dots_w) / 2 - 48
    for i in range(9):
        is_active = i == 1
        sz = 12 if is_active else 10
        dy_off = 640 if is_active else 641
        lb.append(
            rect(
                f"LB Dot {i+1}",
                dots_x0 + i * 20,
                dy_off,
                sz,
                sz,
                fill=SAND if is_active else "none",
                stroke=SAND if is_active else "#8E8970",
                stroke_weight=1,
            )
        )
    lb.append(
        text("LB Dot Counter", "SLIDE 2 OF 9", dots_x0 + 9 * 20 + 14, 640, size=9.2, weight=600, color=SAND, font=FONT_MONO, letter_spacing=0.8)
    )

    # Bottom Interaction Annotation Strip
    annots = [
        ("KEYBOARD", "← / → Previous & Next  ·  Esc Close", SAND),
        ("TOUCH / SWIPE", "Horizontal drag ±50px threshold", "#60A5FA"),
        ("ACCESSIBILITY", 'aria-current="true"  ·  Focus return', "#4ADE80"),
    ]
    aw = (920 - 2 * 16) / 3.0
    for idx, (tag, desc, dot_col) in enumerate(annots):
        ax = 105 + idx * (aw + 16)
        lb.extend([
            rect(f"LB Annot {idx+1}", ax, 676, aw, 46, fill="#221F16", stroke="#403B2C", radius=5),
            ellipse(f"LB Annot Dot {idx+1}", ax + 14, 690, 7, 7, fill=dot_col),
            text(f"LB Annot Tag {idx+1}", tag, ax + 27, 686, size=8, weight=700, color=dot_col, font=FONT_MONO, letter_spacing=0.8),
            text(f"LB Annot Desc {idx+1}", desc, ax + 14, 702, size=8.8, weight=400, color="#D6D1C2", font=FONT_MONO),
        ])

    children.append(
        frame("Lightbox Modal Desktop", lx, ly, lw, lh, fill=LIGHTBOX_BG, stroke="#3D382B", stroke_weight=1, radius=4, children=lb)
    )

    return frame("Page 3 Canvas", 0, 0, CW, CH, fill=BG_CANVAS, clip=True, children=children)


def find_node_id(tree: dict, target_name: str) -> int | None:
    if tree.get("name") == target_name:
        return tree.get("id")
    for ch in tree.get("children", []):
        found = find_node_id(ch, target_name)
        if found is not None:
            return found
    return None


def run_cli(args: list[str]) -> str:
    proc = subprocess.run(
        [FIGCRAFT_CLI, *args],
        check=True,
        capture_output=True,
        text=True,
    )
    return proc.stdout


def main() -> int:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    script_path = OUT_DIR / "_script_pass1.json"
    script_img_path = OUT_DIR / "_script_pass2.json"

    pass1 = [
        {"command": "page.rename", "params": {"name": "01 Wireframe & IA"}},
        {"command": "page.setBackground", "params": {"color": BG_CANVAS}},
        {"command": "node.create", "params": build_page_1()},
        {"command": "page.add", "params": {"name": "02 High-Fi Mockup"}},
        {"command": "page.setBackground", "params": {"color": BG_CANVAS}},
        {"command": "node.create", "params": build_page_2()},
        {"command": "page.add", "params": {"name": "03 Responsive & Lightbox"}},
        {"command": "page.setBackground", "params": {"color": BG_CANVAS}},
        {"command": "node.create", "params": build_page_3()},
    ]
    script_path.write_text(json.dumps(pass1, indent=2), encoding="utf-8")

    print("Running Pass 1 (pages, frames, vectors, typography)...")
    out1 = run_cli(["run", str(script_path), "--out", str(DOC_PATH)])
    if DOC_PATH.exists():
        print(f"Created {DOC_PATH} ({DOC_PATH.stat().st_size:,} bytes)")

    # Locate exact parent frame IDs for embedding real slide PNGs cleanly inside their artboards
    find_script = [
        {"command": "page.select", "params": {"index": 1}},
        {"command": "node.find", "params": {"name": "Desktop High-Fi 1440px", "type": "FRAME"}},
        {"command": "page.select", "params": {"index": 2}},
        {"command": "node.find", "params": {"name": "Mobile Screen 390px", "type": "FRAME"}},
        {"command": "node.find", "params": {"name": "Lightbox Modal Desktop", "type": "FRAME"}},
    ]
    find_path = OUT_DIR / "_find_ids.json"
    find_path.write_text(json.dumps(find_script), encoding="utf-8")
    find_out = run_cli(["run", str(find_path), "--in", str(DOC_PATH)])

    lines = [json.loads(line) for line in find_out.splitlines() if line.strip().startswith("{")]
    hf_frame_id = lines[1]["result"]["ids"][0]
    mob_frame_id = lines[3]["result"]["ids"][0]
    lb_frame_id = lines[4]["result"]["ids"][0]

    tw = (808 - 2 * 16) / 3.0
    th = 104
    pass2 = [
        # Page 2: Selected Work 3 real slide thumbnails inside Desktop High-Fi frame
        {"command": "page.select", "params": {"index": 1}},
        {
            "command": "image.place",
            "params": {
                "path": SLIDE_P1_1,
                "parent": hf_frame_id,
                "name": "Slide 1 Meridian Cover",
                "x": 76,
                "y": 570,
                "width": tw,
                "height": th,
                "mode": "fit",
            },
        },
        {
            "command": "image.place",
            "params": {
                "path": SLIDE_P1_2,
                "parent": hf_frame_id,
                "name": "Slide 2 Meridian Before/After",
                "x": 76 + tw + 16,
                "y": 570,
                "width": tw,
                "height": th,
                "mode": "fit",
            },
        },
        {
            "command": "image.place",
            "params": {
                "path": SLIDE_P1_3,
                "parent": hf_frame_id,
                "name": "Slide 3 Meridian Roadmap",
                "x": 76 + 2 * (tw + 16),
                "y": 570,
                "width": tw,
                "height": th,
                "mode": "fit",
            },
        },
        # Page 3: Mobile real slide thumbnail inside Mobile Screen frame
        {"command": "page.select", "params": {"index": 2}},
        {
            "command": "image.place",
            "params": {
                "path": SLIDE_P1_1,
                "parent": mob_frame_id,
                "name": "Mobile Slide 1 Cover",
                "x": 18,
                "y": 504,
                "width": 294 - 36,
                "height": 130,
                "mode": "fit",
            },
        },
        # Page 3: Lightbox real full 16:9 slide preview inside Lightbox Modal frame
        {
            "command": "image.place",
            "params": {
                "path": SLIDE_P1_2,
                "parent": lb_frame_id,
                "name": "Lightbox Active Slide 2",
                "x": 106,
                "y": 63,
                "width": 918,
                "height": 515,
                "mode": "fill",
            },
        },
        # Return opening view to Page 1
        {"command": "page.select", "params": {"index": 0}},
    ]
    script_img_path.write_text(json.dumps(pass2, indent=2), encoding="utf-8")

    print("Running Pass 2 (embedding real portfolio slide assets inside frames)...")
    run_cli(["run", str(script_img_path), "--in", str(DOC_PATH), "--out", str(DOC_PATH), "--in-place"])

    # Clean up temporary script JSONs
    for p in (script_path, script_img_path, find_path):
        if p.exists():
            p.unlink()

    # Render all 3 pages natively via figcraft-cli render
    pages = [
        ("01 Wireframe & IA", "frame-1.png"),
        ("02 High-Fi Mockup", "frame-2.png"),
        ("03 Responsive & Lightbox", "frame-3.png"),
    ]
    for page_name, png_name in pages:
        out_png = OUT_DIR / png_name
        print(f"Rendering {page_name!r} -> {out_png.name} ...")
        run_cli(["render", str(DOC_PATH), "--page", page_name, "-o", str(out_png)])
        print(f"  wrote {out_png} ({out_png.stat().st_size:,} bytes)")

    info = run_cli(["info", str(DOC_PATH)])
    print("\n--- FIGCRAFT DOC INFO ---")
    print(info.strip())
    return 0


if __name__ == "__main__":
    sys.exit(main())
