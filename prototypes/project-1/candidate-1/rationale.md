# Design Rationale — Editorial Authority (Candidate 1)

## Visual & Strategic Choices
This prototype positions Aaron as a senior communication designer who brings Financial Times / Bain-level rigor to high-stakes corporate and legal advisory material.

- **Palette:** Warm ivory paper (`#F8F6F1`) softens screen glare and signals printed publication authority, paired with deep midnight navy (`#0F1B2D`) for executive anchor blocks, burnished gold (`#B8860B`) for restrained structural accents, and muted hairline rules (`#DDD6C8`) instead of heavy boxes.
- **Typography:** Pairing **Liberation Serif** for editorial display headlines and KPI numerals with **Liberation Sans** for dense body copy creates immediate scanning contrast. **JetBrainsMono NF** is reserved strictly for tracked metadata, gate labels, and page indices.
- **Layout Rhythm:**
  - *Slide 1* uses an asymmetric ivory/navy split with a full-width KPI impact strip so `$420M`, `6 Weeks`, and `3 Jurisdictions` register instantly.
  - *Slide 2* weights the **AFTER** card wider than the **BEFORE** draft (`58%` vs. `38%`) so the viewer experiences the jump from a 45-second text dump to a 5-second executive scan.
  - *Slide 3* anchors a 12-week Gantt grid with explicit owners, phase headers, diamond gates, and a single midnight-navy decision bar.

## Alternatives Considered & Rejected
- **Dark-mode cover or full-bleed photography:** Rejected because stock M&A photography undermines credibility with boardroom audiences and weakens cross-format parity with standalone PDF leave-behinds.
- **Drop shadows and rounded SaaS cards:** Explicitly stripped theme shadows (`effectRef idx="0"`) so hairline rules, bars, and typography read with flat, print-grade precision.
- **Equal 50/50 split on Slide 2:** Rejected so the cluttered raw draft does not compete visually with the distilled executive narrative.
