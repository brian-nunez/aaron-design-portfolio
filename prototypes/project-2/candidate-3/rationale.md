# Design Rationale — Strata Cloud Presentation System (Candidate 3)

## Visual Direction
This 6-page guide positions Aaron as a senior systems designer who builds practical standards for busy executive and tech teams. The **Modern Tech Indigo** palette—crisp white (`#FFFFFF`), midnight ink (`#0B1221`), electric indigo (`#4F46E5`), and bright cyan (`#0891B2`)—supports daylight legibility and reserves color strictly for hierarchy and data focus.

## Key Choices
- **Flat, zero-shadow vectors:** PowerPoint default shape shadow references (`p:style/a:effectRef idx="0"`) and effect lists are stripped in XML so LibreOffice exports crisp, flat shapes matching modern design-system specs.
- **Reliable font pairing:** `Liberation Sans` (static Bold/Regular) handles headings and body copy, while `JetBrainsMono NF` carries hex codes, WCAG ratios, pt sizes, and grid labels for quick technical scanning.
- **Verified WCAG honesty:** Page 2 computes exact contrast ratios in Python. Bright Cyan (`3.68:1`) and Emerald (`3.77:1`) are intentionally marked `AA-Lg` / failing for body text rather than glossing over contrast limits.
- **Side-by-side governance:** Page 6 shows concrete **DON'T vs. DO** mini-slides for density, charts, and alignment so stakeholders immediately grasp the payoff.

## Alternatives Rejected
- **Full dark-mode guide:** Rejected because daily corporate templates need bright, printable white canvases; Midnight Ink is concentrated on the cover panel and token specimen.
- **Variable `Adwaita Sans`:** Rejected for static `Liberation Sans` TTFs to prevent LibreOffice weight-rendering drift.
- **Decorative icons and drop shadows:** Rejected to keep the system calm, lightweight (`55 KB`), and purely structural.
