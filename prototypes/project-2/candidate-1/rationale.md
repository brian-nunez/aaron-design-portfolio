# Design Rationale — Vektor Advisory Presentation & Document System v2.0

## Aesthetic & Strategic Choices
This 6-page guide applies the **Nordic Precision** visual language to prove Aaron's senior systems thinking for advisory and corporate communication roles. Every page obeys the exact 12-column widescreen grid (`0.60"` L/R, `0.50"` T/B, `0.20"` gutters) and 60/30/10 color budget it specifies. PowerPoint theme drop shadows are stripped at the XML level (`p:style/a:effectRef idx="0"` and empty `<a:effectLst/>`) so LibreOffice renders flat, crisp architectural hairlines. Pairing **Noto Sans** (humanist clarity for headlines and prose) with **JetBrainsMono NF** (tabular numerals for hex tokens, WCAG ratios, and measurements) keeps both live decks and exported PDFs metric-identical across platforms.

## Mathematical Rigor Over Decoration
All WCAG 2.1 contrast ratios on Page 2 were calculated directly from relative luminance rather than approximated. This surfaced an honest governance rule: Warm Amber (`#D97706`) measures `3.19:1` against white—failing AA for body text—so the guide restricts it to fills and large highlights paired with Deep Slate Ink (`#0F172A`, `5.60:1 AA`).

## Alternatives Considered & Rejected
- **Dark-mode guide:** Rejected because system guides are often printed and annotated; dark slate is reserved for the `M06 Executive Takeaway` master.
- **Decorative stock imagery:** Rejected to keep focus on hierarchy, measurable tokens, and reusable wireframes.
- **Stacked horizontal Do/Don't rows:** Replaced with three side-by-side columns so every Page 6 mini-slide preserves true 16:9 proportions.
