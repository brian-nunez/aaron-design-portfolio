# Design Portfolio Research & ArtCraft Tooling Reference

> **Purpose:** Reference dossier for building a 3-project design portfolio spanning **PowerPoint presentations (`.pptx`)** and **PDF case study documents**, grounded in real senior/staff/principal designer portfolios from **Google, Microsoft, Figma, and Adobe**, and backed by the local **ArtCraft** suite.

---

## 1. ArtCraft Suite & Local Tooling Audit

### Already Installed on This Machine
| Tool | Version | Format / Purpose | Local Path |
| :--- | :--- | :--- | :--- |
| **ArtCraft Launcher** | `0.14.1` *(latest: `0.21.3`)* | Suite launcher & manager | `/home/brian/.local/bin/artcraft-launcher` |
| **PdfCraft** | `0.18.2` *(latest: `0.23.2`)* | PDF reader, editor, merge/split/secure workbench | `/home/brian/Applications/pdfcraft-0.18.2-linux-x86_64.AppImage` (`pdfcraft`) |
| **WordCraft** | `0.15.2` *(latest: `0.22.0`)* | Word processor (`.docx` / long-form case study drafts) | `/home/brian/Applications/wordcraft-0.15.2-linux-x86_64.AppImage` (`wordcraft`) |
| **FigCraft** | `0.15.1` *(latest: `0.21.0`)* | Interface design & prototyping (UI mockups/flows) | `/home/brian/Applications/figcraft-0.15.1-linux-x86_64.AppImage` (`figcraft`) |
| **GridCraft** | `0.16.1` | Spreadsheets (metrics, research data, tables) | `/home/brian/Applications/gridcraft-0.16.1-linux-x86_64.AppImage` |

### Newly Installed for PowerPoints & PDFs
| Tool | Version | Format / Purpose | Local Path & CLI |
| :--- | :--- | :--- | :--- |
| **DeckCraft** | `0.21.0` | **PowerPoint (`.pptx`)** presentations, slide masters, themes, charts, Morph transitions, PDF/PNG export | `/home/brian/Applications/deckcraft-0.21.0-linux-x86_64.AppImage` (symlinked as `deckcraft`) |
| **DesignCraft** | `0.23.0` | **Editorial PDF & page layout** (InDesign-style multi-column layouts, pull quotes, print/digital case study books) | `/home/brian/Applications/designcraft-0.23.0-linux-x86_64.AppImage` (symlinked as `designcraft`) |
| **PdfCraft CLI** | `0.23.2` | **Headless PDF CLI & MCP** (`pdfcraft-cli`) for programmatic PDF assembly, inspection, export, and verification | `/home/brian/.local/bin/pdfcraft-cli` |

### Optional Craft Apps (Available on GitHub `storytold/*` if Needed Later)
- **PhotoCraft** (`v0.25.0`) — Raster photo editing & device mockup compositing (`github.com/storytold/photocraft`)
- **VectorCraft** (`v0.27.0`) — Vector icons, diagrams, and architecture illustrations (`github.com/storytold/vectorcraft`)

### Recommended Workflow for Our 3 Portfolio Projects
1. **UI Mockups & Diagrams:** `FigCraft` (screens, flows, component specs).
2. **PowerPoint Decks (`.pptx`):** `DeckCraft` (16:9 presentation decks for live portfolio walkthroughs + PDF deck export).
3. **Editorial PDF Case Studies:** `DesignCraft` (structured multi-page case study PDFs) or `WordCraft` (narrative drafts) finalized/verified with `PdfCraft` and `pdfcraft-cli`.

---

## 2. 20 Senior, Staff & Principal Designers (Google, Microsoft, Figma, Adobe)

### Google (5 Designers)
| # | Designer | Role & Background | Portfolio URL | LinkedIn | Focus / Craft Strength |
| :- | :--- | :--- | :--- | :--- | :--- |
| 1 | **Ben Roach** | UX Design Leader at Google (ex-Principal UX Designer at Amazon) | https://www.benroachdesign.com/ | https://www.linkedin.com/in/benroachdesign/ | Org-level AI strategy, moving design teams from static mocks to production code, design tokens |
| 2 | **Alex Lakas** | Senior/Lead AI & Visual Designer (Google Search, Identity & Maps; LinkedIn) | https://alexlakas.com/ | https://www.linkedin.com/in/alexlakas/ | Metric-first headlines, AI-native design systems (50+ components), high-craft prototyping |
| 3 | **Sujit Kumar Pradhan** | Senior / AI Product Designer at Google (ex-Microsoft, Amazon) | https://www.sujitpradhan.com/ | https://www.linkedin.com/in/sujitpradhanux/ | Agentic AI workflows, human-AI interaction patterns, design mentorship |
| 4 | **Pratibha Joshi** | Senior Interaction & Product Designer at Google (ex-Microsoft) | https://www.pratibhajoshi.com/ | https://www.linkedin.com/in/pratibhajoshi/ | Enterprise UX, design systems (Space Design System), NDA/password-protected enterprise work |
| 5 | **Sebastien Gabriel** | Senior Staff Designer at Google (Chrome, ChromeOS, Google Books) | https://www.sebastien-gabriel.com/ | https://www.linkedin.com/in/sebastiengabriel/ | Long-arc product history, visual systems, writing & craft storytelling |

### Microsoft (5 Designers)
| # | Designer | Role & Background | Portfolio URL | LinkedIn | Focus / Craft Strength |
| :- | :--- | :--- | :--- | :--- | :--- |
| 6 | **Anubhuti Jain Singh** | Senior Product Designer at Microsoft (Microsoft 365 Copilot) | https://www.anubhuti.design/ | https://www.linkedin.com/in/theanubhutiuxd/ | Steerable AI experiences, M365 Copilot workflows, crisp problem positioning |
| 7 | **Marcos Rezende** | Senior AI Product Designer & Agentic UX (Microsoft SharePoint / Copilot) | https://marcosrezende.com/ | https://www.linkedin.com/in/marcosrezende/ | Agentic systems with human oversight, enterprise B2B SaaS, transparent algorithmic UI |
| 8 | **Bethany Heck** | Principal / Executive Design Leader (ex-Creative Lead, Microsoft Power BI; Medium; Vox) | https://heckhouse.com/ | https://www.linkedin.com/in/bethanyheck/ | Data visualization at scale, brand + product unification, design leadership narratives |
| 9 | **Charles Honig** | Senior Product Designer (7+ yrs, Microsoft Contracts, Give, Legal Ease) | https://charleshonig.design/ | https://www.linkedin.com/in/charles-honig/ | Legacy enterprise modernization with AI agents, end-to-end shipped apps |
| 10 | **Eemon Roy** | Product Designer at Microsoft (Windows Copilot & OS Integrations) | https://www.eemonroy.com/ | *(listed on site)* | OS-level AI integration (taskbar, system tray), scalable notification systems |

### Figma (5 Designers)
| # | Designer | Role & Background | Portfolio URL | LinkedIn | Focus / Craft Strength |
| :- | :--- | :--- | :--- | :--- | :--- |
| 11 | **Marco Cornacchia** | Product Designer (Figma / Turf / Founding Designer at CommandDot) | https://www.marco.fyi/ | https://www.linkedin.com/in/marcocornacchia/ | Opinionated product storytelling, OS concepts (DotOS), CLI-inspired productivity UX |
| 12 | **Jenny Wen** | Design Lead (Anthropic) & former Director of Design at Figma (FigJam, Growth) | https://jennywen.ca/ | https://www.linkedin.com/in/jenny-wen/ | 0-to-1 flagship launches (FigJam), editorial minimalism, writing-driven portfolio |
| 13 | **Haolun Yang** | Interaction Designer & Prototyper (ex-Figma, Apple-awarded) | https://www.haolunyang.com/ | *(listed on site)* | Interaction & motion craft, design engineering, spatial computing (visionOS) |
| 14 | **Tee Hodgson** | Brand & Product Designer (Figma) | https://tee.works/ | https://www.linkedin.com/in/teezilla/ | Visual identity + product craft crossover, clean visual presentation |
| 15 | **Airla Fan** | Brand, Motion & Digital Product Designer (Figma) | https://airladesigns.com/ | https://www.linkedin.com/in/airlafan/ | Visual tour storytelling, branding + motion + digital product integration |

### Adobe (5 Designers)
| # | Designer | Role & Background | Portfolio URL | LinkedIn | Focus / Craft Strength |
| :- | :--- | :--- | :--- | :--- | :--- |
| 16 | **Rishi Sinha** | UX Leader & Principal Product Strategist (20+ yrs, Adobe Elements & GenAI) | https://rishisinha.framer.website/ | https://www.linkedin.com/in/rishisinha/ | Strategic modernization of legacy suites, consumer GenAI trust & adoption |
| 17 | **Sparsh Paliwal** | Senior Product Designer at Adobe (Spectrum Design System) | https://www.sparshpaliwal.com/ | https://www.linkedin.com/in/sparsh-paliwal/ | Systems-engineering mindset, iOS design systems, accessibility & Figma plugins |
| 18 | **Jon Rodz** | UX Designer (Adobe Express, Amazon Prime Air) | https://www.jonrodz.com/ | *(listed on site)* | Mobile in-editor contextual feature discovery, physical + digital UX flows |
| 19 | **Sheetal Dwivedi** | Senior Creative & Product Designer (~10 yrs, Adobe / Graphy / Unacademy) | https://sheetaldwivedi.com/ | *(listed on site)* | Illustration-rich creative direction, marketing + product visual systems |
| 20 | **Apeksha Jain** | Product & Interaction Designer (Adobe) | https://www.apekshajain.com/ | https://www.linkedin.com/in/apeksha-design/ | Multidisciplinary interaction design, dashboards, rapid prototyping & ambient UI |

---

## 3. 38 Curated Portfolio Projects (Across All 20 Designers)

### Google Projects (10)
1. **From Mocks to Code (Google PSS AI Strategy)** — Ben Roach — https://www.benroachdesign.com/work/google-ai
2. **Google Platform UX & Scale** — Ben Roach — https://www.benroachdesign.com/work/google
3. **Amazon Principal UX Platform** — Ben Roach — https://www.benroachdesign.com/work/amazon
4. **AI Agents for Everyday Investors** — Alex Lakas — https://alexlakas.com/
5. **50+ Component AI-Native Design System** — Alex Lakas — https://alexlakas.com/
6. **$17M AI Data Infrastructure (10x Faster)** — Alex Lakas — https://alexlakas.com/
7. **Space Design System** *(password-protected enterprise example)* — Pratibha Joshi — https://www.pratibhajoshi.com/project/space
8. **Microsoft Sales Experience** *(password-protected enterprise example)* — Pratibha Joshi — https://www.pratibhajoshi.com/project/microsoft-sales-experience
9. **Content Marketing Platform** — Pratibha Joshi — https://www.pratibhajoshi.com/project/content-marketing
10. **Chrome & ChromeOS Visual Identity / Googlebook** — Sebastien Gabriel — https://www.sebastien-gabriel.com/

### Microsoft Projects (11)
11. **Microsoft Power BI Experience** — Bethany Heck — https://heckhouse.com/work/microsoft-power-bi-experience/
12. **Leading Design at Medium** — Bethany Heck — https://heckhouse.com/work/medium/
13. **Vox Media Design Systems** — Bethany Heck — https://heckhouse.com/work/vox-media/
14. **Microsoft Contracts (AI Modernization)** — Charles Honig — https://charleshonig.design/contracts
15. **Transit Stats App (0-to-1 Personal Analytics)** — Charles Honig — https://charleshonig.design/transitstats
16. **Researcher Agent on the Windows Taskbar** — Eemon Roy — https://www.eemonroy.com/researcher
17. **A Scalable Copilot Notification System** — Eemon Roy — https://www.eemonroy.com/notifications
18. **Copilot in Windows System Tray** — Eemon Roy — https://www.eemonroy.com/system-tray
19. **NearLens (Wearable AI Privacy & Consent iOS App)** — Marcos Rezende — https://marcosrezende.com/work/nearlens-app
20. **SharePoint Enterprise News / Hive Drops** — Marcos Rezende — https://marcosrezende.com/work/hive-drops
21. **Qlik Application Automation (iPaaS)** — Marcos Rezende — https://marcosrezende.com/work/qlik-application-automation

### Figma Projects (7)
22. **DotOS (Context-Aware Personal Computer OS Concept)** — Marco Cornacchia — https://www.marco.fyi/work/dotos
23. **Availability for CommandDot (CLI Scheduling UX)** — Marco Cornacchia — https://www.marco.fyi/work/availability
24. **Availability Links** — Marco Cornacchia — https://www.marco.fyi/work/availability-links
25. **CommandDot Color System** — Marco Cornacchia — https://www.marco.fyi/work/commanddot-colors
26. **FigJam 0-to-1 Launch & Growth Notes** — Jenny Wen — https://jennywen.ca/
27. **visionOS Spatial Computing Prototypes** — Haolun Yang — https://www.haolunyang.com/
28. **Selected Brand & Interface Systems** — Airla Fan — https://airladesigns.com/

### Adobe Projects (10)
29. **Redesigning Adobe Elements for Strategic Market Fit** — Rishi Sinha — https://rishisinha.framer.website/projects/modernization
30. **Providing Complex AI Tech to Consumer Users (Adobe GenAI)** — Rishi Sinha — https://rishisinha.framer.website/projects/gen-ai
31. **Converta (AI-Native Commerce Platform, 0-to-1)** — Rishi Sinha — https://rishisinha.framer.website/projects/converta
32. **Adobe Spectrum iOS Design System** — Sparsh Paliwal — https://www.sparshpaliwal.com/spectrum-ios
33. **Forma11y (Accessibility Tooling)** — Sparsh Paliwal — https://www.sparshpaliwal.com/forma11y
34. **The Figma Plugin Guy (Designer Productivity Tools)** — Sparsh Paliwal — https://www.sparshpaliwal.com/the-figma-plugin-guy
35. **Adobe Express Mobile Contextual Feature Discovery** — Jon Rodz — https://www.jonrodz.com/adobe-express
36. **Amazon Prime Air Autonomous Drone Delivery UX** — Jon Rodz — https://www.jonrodz.com/amazon-prime-air
37. **Graphy Creator Platform Website & Visual System** — Sheetal Dwivedi — https://sheetaldwivedi.com/portfolio/graphy/
38. **Creator Console (IP Governance & Management Dashboard)** — Apeksha Jain — https://www.apekshajain.com/creator-console

---

## 4. 12 Solid Deep-Dive Case Studies (Structural Teardowns)

These 12 verified, publicly readable case studies represent the strongest structural templates to study and adapt for our **PowerPoint** and **PDF** portfolio projects:

### 1. From Mocks to Code — Ben Roach (Google)
- **URL:** https://www.benroachdesign.com/work/google-ai
- **Problem:** Google's Privacy, Safety & Security (PSS) UX org (17 designers & UX engineers) had no shared AI strategy while cyberattack complexity escalated.
- **Process & Strategy:** Wrote the AI strategy, reshaped team OKRs, and shifted designers from static mockups to shipping working production code with AI-assisted workflows.
- **Outcomes:** Faster intake questionnaires with agent assistance; elevated org-wide OKRs; measurable percentage of UX team shipping production code.
- **What to borrow for decks/PDFs:** Lead slide/page 1 with an **Executive Metric Grid** (team size, users protected, speed gain, org shift) before diving into narrative.

### 2. Microsoft Power BI Experience — Bethany Heck (Microsoft)
- **URL:** https://heckhouse.com/work/microsoft-power-bi-experience/
- **Problem:** Turning dense enterprise datasets into approachable, interactive visual reports while unifying brand, marketing, and product UX.
- **Process & Strategy:** Doubled the design team, aligned brand and product visual language, and elevated data visualization craft across all product surfaces.
- **Outcomes:** Cohesive product-and-brand system adopted across Microsoft's flagship BI platform.
- **What to borrow for decks/PDFs:** Show **high-density data visualization before/afters** with generous whitespace and clear typographic hierarchy—ideal for PDF case study spreads.

### 3. Microsoft Contracts: Modernizing a Legacy Platform with AI — Charles Honig (Microsoft)
- **URL:** https://charleshonig.design/contracts
- **Problem:** Microsoft's legacy platform managing 1M+ contracts was outdated and forced heavy manual effort to locate clauses and documents.
- **Process & Strategy:** End-to-end IA redesign paired with an embedded AI agent for fast search and contract management; built internally first, then expanded externally.
- **Outcomes:** Reached 30,000+ monthly visits with dramatically reduced manual search friction.
- **What to borrow for decks/PDFs:** Classic **"Legacy Pain -> AI-Assisted Workflow -> Quantified Adoption"** 3-act slide arc.

### 4. Researcher Agent on the Taskbar — Eemon Roy (Microsoft)
- **URL:** https://www.eemonroy.com/researcher
- **Problem:** Microsoft 365 Copilot shifted from quick Q&A to long-running autonomous research tasks—needing a persistent, non-intrusive OS-level home.
- **Process & Strategy:** Integrated long-running agent status directly into the Windows taskbar, balancing ambient visibility with zero interruption.
- **Outcomes:** Established the OS-level UX pattern for asynchronous Copilot agents.
- **What to borrow for decks/PDFs:** Frame around a **single sharp thesis sentence** (*"The day Copilot stopped answering questions and started doing work"*) and show state transitions (idle -> working -> ready).

### 5. Copilot in Windows System Tray & Notification System — Eemon Roy (Microsoft)
- **URL:** https://www.eemonroy.com/system-tray | https://www.eemonroy.com/notifications
- **Problem:** A single-item system tray menu needed to evolve into a scalable entry point and notification architecture for over 1M Windows users.
- **Process & Strategy:** Audited entry-point friction, defended a clean scalable system against feature bloat, and designed tiered notification rules.
- **Outcomes:** Scaled cleanly to 1M+ Windows users with unified notification ergonomics.
- **What to borrow for decks/PDFs:** Great blueprint for a **Systems & Constraints** project showing how you defended simplicity under heavy stakeholder pressure.

### 6. Redesigning Adobe Elements for Strategic Market Fit — Rishi Sinha (Adobe)
- **URL:** https://rishisinha.framer.website/projects/modernization
- **Problem:** Adobe Elements faced a relevance crisis against lightweight mobile/web competitors, and multiple prior modernization attempts had stalled under legacy constraints.
- **Process & Strategy:** Diagnosed why previous efforts stalled, built a phased modernization strategy, and aligned product architecture with modern consumer workflows.
- **Outcomes:** Broke multi-year strategic gridlock and repositioned the product line.
- **What to borrow for decks/PDFs:** Explicitly call out **constraints and failed prior attempts**—this immediately signals senior/principal-level thinking in a PDF or deck.

### 7. Providing Complex AI Tech to Consumer Users — Rishi Sinha (Adobe)
- **URL:** https://rishisinha.framer.website/projects/gen-ai
- **Problem:** Making Adobe's powerful Generative AI feel invisible, familiar, and trustworthy for everyday "Memory Keeper" photo users rather than intimidating them with prompt engineering.
- **Process & Strategy:** Embedded GenAI inside familiar guided edits, monitored task completion honestly, and iterated where real-world completion lagged behind initial adoption.
- **Outcomes:** Higher-than-expected feature adoption paired with honest post-launch iteration on task completion.
- **What to borrow for decks/PDFs:** Include an **Honest Reflection / What Didn't Work First** slide—reviewers trust case studies that show real post-launch iteration.

### 8. DotOS: Context-Aware OS for a More Personal Computer — Marco Cornacchia (Figma)
- **URL:** https://www.marco.fyi/work/dotos
- **Problem:** Modern operating systems know too little about a user's active context, forcing constant window-switching and cognitive overhead.
- **Process & Strategy:** Designed a vision/concept OS centered on active context, linking docs, messages, and tools around intent rather than app silos.
- **Outcomes:** Widely shared concept piece demonstrating systems vision and interaction craft.
- **What to borrow for decks/PDFs:** Shows how a **0-to-1 Vision / Concept Project** can shine in a portfolio when framed with crisp storytelling and visual polish.

### 9. Availability for CommandDot — Marco Cornacchia (Figma)
- **URL:** https://www.marco.fyi/work/availability
- **Problem:** Scheduling meetings across time zones via plain text was slow and error-prone.
- **Process & Strategy:** As Founding Product Designer (hire #1), designed a keyboard-first, CLI-inspired productivity tool for sharing plain-text availability in seconds.
- **Outcomes:** Shipped core 0-to-1 workflow defining the startup's flagship interaction model.
- **What to borrow for decks/PDFs:** Focus tightly on **one core micro-workflow** and show step-by-step interaction clarity (great for sequential PowerPoint slides).

### 10. Adobe Spectrum iOS Design System — Sparsh Paliwal (Adobe)
- **URL:** https://www.sparshpaliwal.com/spectrum-ios
- **Problem:** Translating Adobe's cross-platform Spectrum design language into native iOS patterns without sacrificing either Apple HIG familiarity or Adobe brand coherence.
- **Process & Strategy:** Combined engineering fluency with component-level visual rigor across tokens, states, and accessibility.
- **Outcomes:** Production-ready iOS design system components used across Adobe mobile apps.
- **What to borrow for decks/PDFs:** Ideal reference if one of our 3 portfolio projects is a **Design System / Component Architecture** PDF or deck.

### 11. Adobe Express Mobile Contextual Feature Discovery — Jon Rodz (Adobe)
- **URL:** https://www.jonrodz.com/adobe-express
- **Problem:** Mobile users inside the Adobe Express editor struggled to discover relevant editing features at the exact moment they needed them.
- **Process & Strategy:** Partnered closely with PM and engineering to narrow a broad discovery brief into targeted, contextual in-editor guidance.
- **Outcomes:** Clear, actionable mobile guidance flows validated with cross-functional partners.
- **What to borrow for decks/PDFs:** Clean cross-functional credit header (`UX / PM / Dev / Manager`) and tight scoping from ambiguous brief -> focused solution.

### 12. Transit Stats App (0-to-1 Shipped Product) — Charles Honig (Microsoft)
- **URL:** https://charleshonig.design/transitstats
- **Problem:** Daily Chicago CTA transit riders had no way to track and visualize their personal transit analytics.
- **Process & Strategy:** Designed brand, UI/UX, and website while building both backend and frontend with AI tools—taking the product from concept to App Store launch in 4 months.
- **Outcomes:** Live shipped iOS app demonstrating full-stack product craft and end-to-end ownership.
- **What to borrow for decks/PDFs:** Shows the power of **end-to-end craft (Brand + UX + Shipped Build)** as a standout third portfolio piece.

---

## 5. Blueprint for Our 3-Project Portfolio (PowerPoint + PDF Formats)

To match the bar of these 20 senior designers across **PowerPoint (`.pptx`)** and **PDF** deliverables, each of our 3 projects should ship as a **paired deliverable**:
1. **Presentation Deck (`.pptx` via DeckCraft, 16:9 widescreen, 12–16 slides):** Scannable, visual-first, minimal body copy, built for live walkthroughs and quick recruiter scanning.
2. **Deep-Dive Case Study PDF (via DesignCraft / PdfCraft, Letter or 16:9 editorial PDF, 6–10 pages):** Self-contained, print-sharp typography, full context, trade-offs, architecture diagrams, and outcomes for asynchronous review.

### Recommended 8-Section Narrative Arc (Consistent Across All 3 Projects)
1. **Cover & Executive Summary (TL;DR):** Project title, role, timeline, team, and 3 headline impact metrics upfront.
2. **The Problem & Stakes:** Why this mattered to users and the business (concise, concrete).
3. **Constraints & Ambiguity:** Technical debt, legacy limits, or competing stakeholder goals navigated.
4. **Research & Key Turning Points:** 2–3 pivotal insights that changed the direction (skip generic sticky-note dumps).
5. **System & Architecture:** Flows, information architecture, or component/token structure.
6. **Final High-Fidelity Execution:** Hero screens, before/after comparisons, and annotated key interactions.
7. **Measurable Outcomes:** Quantitative metrics + qualitative validation.
8. **Reflection & Trade-Offs:** What you deliberately left out and what you would iterate next.
