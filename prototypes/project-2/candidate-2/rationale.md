# Rationale — Candidate 2: Editorial Warmth (*Alder & Co.*)

## Design Choices
This 6-page system guide treats a presentation standard like a publication rather than a corporate checklist. Warm Cream (`#FAF7F2`) paper, Espresso Charcoal (`#1C1917`) ink, and flat hairline rules (`#E7E0D6`) create calm authority across both PowerPoint decks and standalone PDFs. Terracotta (`#C2410C`) anchors hierarchy and focal highlights, while Deep Sage (`#3F6212`) signals positive states and "DO" guidance. **Liberation Serif** carries editorial headlines, **Liberation Sans** handles readable UI and body copy, and **JetBrainsMono NF** keeps hex codes, contrast ratios, point sizes, and grid math scannable. Every WCAG 2.1 contrast ratio is computed mathematically in Python, flagging Terracotta on Linen (`4.45:1 LG`) as large-text-only. Default PowerPoint shape shadows (`effectRef idx="0"`) are stripped so LibreOffice renders flat, crisp vectors.

## Alternatives Considered
- **Dark-mode cover:** Considered a full Charcoal (`#1C1917`) cover for contrast, but kept the cream canvas so the guide immediately models the 60/30/10 daylight balance teams use most often. Dark framing appears only inside wireframe `L06 · Executive Takeaway`.
- **Vertical DO/DON'T columns:** Tested three stacked vertical columns on Page 6, but chose horizontal rows so every mini-slide preserves wide landscape proportions.

## Rejected Ideas
- **Drop shadows and thick card borders:** Cut to prevent visual noise and inconsistent PDF rendering.
- **Scaled-down type specimens:** Rejected so `44pt` through `11pt` render at true point size on Page 3.
- **Gradients and decorative icons:** Omitted in favor of flat modular wireframes, direct-labeled charts, and generous whitespace.
