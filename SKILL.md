---
name: html-to-pptx
description: >-
  Generate executive-grade 16:9 PowerPoint (.pptx) decks by authoring
  layout-controlled HTML/CSS slides, measuring exact rendered DOM coordinates in
  headless Edge/Chrome, and converting every card, accent stripe, table, image,
  and styled text run into native editable PPTX shapes. Use whenever the user
  asks to create, redesign, or convert HTML slides into PowerPoint presentations,
  annual reports, technical roadmaps, or high-density dashboard slides.
---

# HTML-to-PPTX Presentation Generator

Build presentations through **HTML-first layout -> Browser DOM measurement -> Native `.pptx` conversion -> Visual inspection** instead of guessing `python-pptx` coordinates directly. Modern CSS Grid/Flexbox handles spacing, alignment, wrapping, and overflow deterministically, while headless browser `getBoundingClientRect()` feeds exact pixel coordinates into `python-pptx`.

## Prerequisites

- Python 3.10+ with packages in [requirements.txt](./requirements.txt): `pip install -r ./requirements.txt`
- A local Chromium-based browser (`Microsoft Edge` or `Google Chrome`, auto-detected on Windows/macOS/Linux)
- Optional for final `.pptx` visual QA: Microsoft PowerPoint (Windows COM) or LibreOffice + `pdftoppm`

## Workflow

### Step 1: Author Controlled 16:9 HTML Slides

Read [html-css-guide.md](./references/html-css-guide.md) before authoring HTML.

Key authoring rules:
1. Place every slide inside a `<section class="slide">` locked to `width: 1280px; height: 720px;`. Multi-slide decks go in one HTML file with multiple `.slide` sections (or across separate HTML files).
2. Design with clean hierarchy: **1 primary color + 1 accent color + neutral grays**, concise scannable copy, and balanced whitespace. Highlight only genuine key metrics/decisions.
3. Stick to the CSS subset in [html-css-guide.md](./references/html-css-guide.md) (Grid, Flexbox, `linear-gradient`, `border-radius`, single-side accent borders, native `<table>`, `<img>`, simple `::before` dots) and avoid transforms, `box-shadow`, or `backdrop-filter`.
4. Put browser-only preview controls (e.g., export toolbar) inside `.float-tools`, and put slide top headers inside `.slide-head` if the user might later export body-only content for a corporate template.

### Step 2: Convert HTML to Native Editable `.pptx`

Run [html_to_pptx.py](./scripts/html_to_pptx.py):

```bash
# Multi-slide HTML -> single .pptx + 2x HiDPI PNGs
python ./scripts/html_to_pptx.py deck.html -o deck.pptx --png-dir ./out_png

# Merge multiple HTML files into one .pptx
python ./scripts/html_to_pptx.py slide1.html slide2.html -o combined.pptx

# Corporate-template body-only mode (hides .slide-head)
python ./scripts/html_to_pptx.py deck.html -o deck_body.pptx --no-header

# Also export rendered .pptx slide images for visual QA
python ./scripts/html_to_pptx.py deck.html -o deck.pptx --preview-dir ./qa_preview
```

### Step 3: Visually Inspect Rendered Output

Never trust coordinate math blindly — inspect both:
1. Browser-rendered PNG (`--png-dir`) to confirm the HTML layout itself has zero clipping or crowding.
2. Actual `.pptx` rendered preview (`--preview-dir` via PowerPoint/LibreOffice) to confirm zero overlapping shapes, zero missing spaces after inline badges, and zero unwanted orphan character line-wraps under Microsoft YaHei metrics.

If any box overflows or wraps awkwardly in PowerPoint, adjust card padding, widen column/flex proportions, or tighten copy in the HTML source and re-run Step 2.

### Step 4: Deliver Clean Outputs

Present the generated `.pptx` (and optional `.html` / `.png` files) to the user cleanly, noting whether edits inside PowerPoint are native shapes/tables/textboxes.
