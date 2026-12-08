# html-to-pptx-skill

An AI Agent Skill & lightweight CLI tool that builds high-fidelity, **100% native editable PowerPoint (`.pptx`)** presentations using an **HTML-first layout + headless browser DOM measurement** pipeline.

> 先用受控 HTML/CSS（Grid / Flexbox）把页面排版做到像素级精准，再通过本地无头 Edge/Chrome 实测每个元素的真实 DOM 坐标，自动转换成原生可编辑 `.pptx`（圆角卡片、线性渐变、单边强调色条、原生表格、图片、混排富文本），告别手算 `python-pptx` 坐标导致的重叠与错位。

---

## Preview (Real PowerPoint Renders)

Generated from [`examples/quarterly_review.html`](examples/quarterly_review.html) via `scripts/html_to_pptx.py` and rendered directly by PowerPoint:

| Slide 1: Executive Summary & Architecture | Slide 2: Roadmap & Native Table |
| --- | --- |
| ![Slide 1 Preview](docs/preview_slide1.png) | ![Slide 2 Preview](docs/preview_slide2.png) |

---

## Why HTML -> DOM Measurement -> Native `.pptx`?

| Approach | Layout Precision | PowerPoint Editability | Dependencies |
| --- | --- | --- | --- |
| Direct `python-pptx` coordinates | Easy to overlap or overflow | Native shapes | Minimal |
| Screenshot-to-PPTX | Pixel-identical | **Not editable** (bitmap) | Browser |
| **`html-to-pptx` (This Project)** | **Browser Flexbox/Grid accuracy** | **100% Native editable shapes & tables** | Edge/Chrome + Python |

---

## Features

- **Zero Node / Playwright Dependency**: Uses standard Python + local Edge or Chrome (`--headless --dump-dom`).
- **Cross-Platform**: Auto-detects Microsoft Edge / Google Chrome on Windows, macOS, and Linux.
- **Multi-Slide & Multi-File**: Convert a single multi-slide HTML file or merge multiple HTML files into one `.pptx`.
- **High-Fidelity OOXML Mapping**:
  - `linear-gradient(...)` -> Native PowerPoint `<a:gradFill>` with correct OOXML element order & alpha transparency
  - Rounded cards, multi-side dashed/dotted borders, single-side accent stripes, `::before` indicator dots
  - Native PowerPoint `<table>` preserving column widths, row heights, fills, borders, and alignment
  - Rich mixed inline text (`<b>`, `<span>`, `<i>`, `<br>`) with CJK (`Microsoft YaHei`) font & spacing safeguards
  - `<img>` support (local paths, `file://`, base64 data URIs)
- **Corporate Template Mode (`--no-header`)**: Strip `.slide-head` automatically to export clean body content for pasting into company master templates.
- **Built-in Visual QA**: Optional `--png-dir` (2× HiDPI browser PNGs) and `--preview-dir` (PowerPoint COM on Windows / LibreOffice on Linux & macOS).

---

## Quick Start

### 1. Install Python Dependencies

```bash
pip install -r requirements.txt
```

### 2. Convert HTML to `.pptx`

```bash
# Convert multi-slide HTML deck to native editable .pptx
python scripts/html_to_pptx.py examples/quarterly_review.html -o examples/quarterly_review.pptx

# Also export 2x HiDPI PNGs and PowerPoint QA previews
python scripts/html_to_pptx.py examples/quarterly_review.html -o examples/quarterly_review.pptx --png-dir ./out_png --preview-dir ./docs

# Merge multiple slide files into one deck
python scripts/html_to_pptx.py slide1.html slide2.html -o merged.pptx

# Export body-only slides without .slide-head header
python scripts/html_to_pptx.py examples/quarterly_review.html -o body_only.pptx --no-header
```

### CLI Options

| Flag | Default | Description |
| --- | --- | --- |
| `inputs` | *(required)* | One or more HTML files to convert and merge in order |
| `-o`, `--output` | `<first_input>.pptx` | Output `.pptx` file path |
| `--slide-selector` | `.slide` | CSS selector for each slide root element |
| `--width`, `--height` | `1280`, `720` | Slide dimensions in CSS pixels (16:9 at 96 DPI) |
| `--no-header` | `false` | Hide `.slide-head` before layout extraction & screenshot |
| `--hide-selector` | `[]` | Extra CSS selector(s) to hide (repeatable) |
| `--font` | `Microsoft YaHei` | Default font family applied to East Asian & Latin runs |
| `--browser` | auto-detect | Custom path to Edge / Chrome binary |
| `--png-dir` | `None` | Export 2× HiDPI browser PNG screenshots per slide |
| `--preview-dir` | `None` | Export rendered `.pptx` PNGs (PowerPoint COM / LibreOffice) |

---

## Use as an AI Agent Skill

Copy this folder (or symlink it) into your agent's skills directory:

- **Antigravity (Global User Skills)**: `~/.agents/skills/html-to-pptx/`
- **Claude Code / Codex / Project Workspace**: `<your-repo>/.agents/skills/html-to-pptx/` or `~/.claude/skills/html-to-pptx/`

Required skill files included in this repository:
- [`SKILL.md`](SKILL.md) — Agent workflow instructions & YAML trigger metadata
- [`references/html-css-guide.md`](references/html-css-guide.md) — Supported CSS subset & layout rules
- [`scripts/html_to_pptx.py`](scripts/html_to_pptx.py) — Converter CLI

---

## Architecture

```text
HTML/CSS Slides (.slide 1280x720)
        │
        ▼  Headless Edge / Chrome (--dump-dom)
Computed DOM Geometry + Styles (JSON)
  ├── Backgrounds & linear-gradients -> Native Shapes / Gradient Fills
  ├── Single-side borders & ::before  -> Native Accent Bars / Dots
  ├── <table>                         -> Native PPTX Tables
  ├── <img>                           -> Embedded Pictures
  └── Leaf & Inline Runs              -> TextBoxes (font metrics tuned for CJK)
        │
        ▼  python-pptx + lxml
Editable .pptx Deck  ──►  Optional Visual QA (--preview-dir)
```

---

## License

MIT License — see [`LICENSE`](LICENSE).
