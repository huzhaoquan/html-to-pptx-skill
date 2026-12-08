# Controlled HTML/CSS Authoring Guide for `html-to-pptx`

Follow this CSS subset so every DOM node translates cleanly 1:1 into native PowerPoint shapes, tables, images, and text boxes.

## 1. Canvas & Multi-Slide Structure

Every `.slide` must declare exact 16:9 CSS pixel dimensions (`1280px x 720px`, mapped 1:1 at 96 DPI to `13.333in x 7.5in`):

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: "Microsoft YaHei", "PingFang SC", sans-serif; background: #F1F5F9; }
    .slide {
      width: 1280px;
      height: 720px;
      padding: 28px 36px;
      background: #FFFFFF;
      display: flex;
      flex-direction: column;
      gap: 16px;
      overflow: hidden;
    }
  </style>
</head>
<body>
  <section class="slide">
    <header class="slide-head">...</header>
    <main class="slide-body">...</main>
  </section>
  <section class="slide">
    ...
  </section>
</body>
</html>
```

## 2. Supported Features (Convert 1:1)

| CSS / HTML Feature | Native PPTX Output | Notes |
| --- | --- | --- |
| CSS Grid & Flexbox (`display: grid/flex`) | Exact x/y/w/h positioned shapes | Evaluated directly by Chromium/Edge |
| `background-color` (incl. `rgba`) | Solid fill with `<a:alpha>` | Alpha preserved on light & dark themes |
| `linear-gradient(angle, c1, c2)` | Native `<a:gradFill>` | Supports deg / `to right` / `to bottom` |
| `border-radius` | Rounded rectangle adjustment | Kept proportional to CSS radius |
| Uniform 4-side border (`solid` / `dashed` / `dotted`) | Shape outline + `<a:prstDash>` | Rendered cleanly on boxes |
| Single-side accent border (`border-left`, `border-top`, `border-bottom`) | Dedicated thin accent bar or divider line | Works well on KPI cards and headers |
| Native `<table>` (`tr`, `th`, `td`) | Native PowerPoint Table | Preserves col widths, row heights, fills, borders, runs |
| `<img>` (relative path, `file://`, base64 data URI) | Embedded picture (`add_picture`) | Ideal for logos, diagrams, charts |
| Inline rich text (`<b>`, `<strong>`, `<span>`, `<i>`, `<br>`) | Multi-run formatted paragraphs | Respects `margin-right >= 2px` spacing & `<br>` newlines |
| `::before` bullet dot (`width/height < 25px`) | Small circle/pill indicator shape | Keep fixed `left` / `top` offset |

## 3. Avoid These CSS Features

`html_to_pptx.py` intentionally skips complex raster-only CSS effects so everything stays crisp and native-editable:

- `transform: rotate(...)`, `scale(...)`, `skew(...)` on inner cards
- `box-shadow`, `text-shadow`, `backdrop-filter`, CSS `filter`
- Negative margins that intentionally overlap unrelated text blocks
- `position: fixed` or viewport-dependent units (`vw`, `vh`) inside `.slide`
- Inline complex `<svg>` charts — instead, export charts as high-DPI PNG/SVG `<img>` assets or construct cards/bars with HTML `div`s
- Pseudo-elements (`::before` / `::after`) containing text strings (`content: "01"`) — use real HTML spans (`<i>01</i>`) so PowerPoint keeps them editable!

## 4. Typography & Visual Design Rules

1. **Font scale at 1280x720**:
   - Slide title: `22px–26px` bold
   - Section title: `14px–16px` bold
   - Body text: `11.5px–13px` (`line-height: 1.45–1.6`)
   - Captions / tags: `10px–11px`
2. **Prevent Microsoft YaHei line-wrap drift**:
   - PowerPoint measures East Asian fonts slightly wider than Chromium. Leave `10–15%` breathing room inside narrow cards/columns rather than packing lines edge-to-edge.
3. **Color discipline**:
   - Use **one primary brand color** + **one highlight accent** + neutral slates (`#0F172A`, `#334155`, `#64748B`, `#E2E8F0`).
   - Reserve tinted backgrounds and bold accent numbers strictly for genuine KPIs or executive takeaways — not every decorative badge.
4. **Corporate template compatibility**:
   - Keep the top title bar inside `.slide-head`. Passing `--no-header` strips `.slide-head` cleanly so slides can be pasted straight into a corporate master deck.
