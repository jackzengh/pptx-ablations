---
name: html-to-pptx
description: Convert HTML slide decks into editable PowerPoint (.pptx) files using browser-based DOM measurement
---

# html-to-pptx Skill

Use this skill when you need to turn an HTML slide deck into a **native, editable
PowerPoint file**. The tool opens the HTML in a headless Chromium browser
(via Playwright), measures the exact pixel position of every element, and maps
those elements to real PPTX shapes — so the result is editable in PowerPoint,
not just a screenshot.

The vendored package source lives next to this file (`src/`, `examples/`,
`pyproject.toml`, `README.md`, `LICENSE`). Package: `html-to-pptx` v0.2.1, MIT.

## When to use it

- You have (or can generate) an HTML deck and want a `.pptx` whose text, colors,
  and shapes remain editable.
- You want to script deck generation from web tech (HTML/CSS) instead of
  authoring slides directly.

Do **not** use it for pixel-perfect rendering of arbitrary web pages — it
targets slide-structured HTML, and some CSS features are unsupported (see
Limitations).

## Install

```bash
pip install html-to-pptx
python -m playwright install chromium    # one-time: downloads the headless browser
```

Optional comparison/QA extra (adds Pillow + PyMuPDF):

```bash
pip install "html-to-pptx[compare]"
```

To install the vendored copy in this repo instead of from PyPI:

```bash
pip install ./skills/html-to-pptx
python -m playwright install chromium
```

Requires Python ≥ 3.10. Core dependencies: `python-pptx`, `playwright`, `lxml`.

## HTML input requirements

- Each slide is a `<section class="slide">` element.
- The canvas is **1920×1080** (16:9). Author your CSS against that size.
- Fonts referenced in the HTML must also be installed on the machine running the
  conversion (fonts are not embedded).

See `examples/demo.html` in this folder for a working reference deck.

## Usage

### CLI (simplest)

```bash
html-to-pptx deck.html deck.pptx
```

### Python — one-shot

```python
import asyncio
from html_to_pptx import convert

asyncio.run(convert("deck.html", "deck.pptx"))
```

`convert` is async — run it inside an event loop (`asyncio.run(...)`).

### Python — two-stage (measure, then customize before saving)

Split the pipeline when you want to tweak the deck programmatically (via
`python-pptx`) before writing the file:

```python
import asyncio
from html_to_pptx import extract_measurements, render_pptx

async def main():
    measurements = await extract_measurements("deck.html")  # browser DOM measurement (async)
    prs = render_pptx(measurements)                         # build a python-pptx Presentation (sync)
    prs.slides[0].shapes[0].text = "Custom title"           # edit with the python-pptx API
    prs.save("deck.pptx")

asyncio.run(main())
```

`render_pptx` returns a standard `python-pptx` `Presentation`, so anything that
library can do (add notes, swap text, restyle shapes) works here.

## Public API

| Symbol | Kind | Purpose |
| --- | --- | --- |
| `convert(html_path, pptx_path)` | async | End-to-end HTML file → saved `.pptx`. |
| `extract_measurements(html_path)` | async | Open HTML in Chromium, return measured element data. |
| `render_pptx(measurements)` | sync | Turn measurements into a `python-pptx` `Presentation`. |

Console scripts: `html-to-pptx` (convert) and `html-to-pptx-compare`
(visual diff QA tool, needs the `[compare]` extra).

## What converts well

Text with fonts/colors, mixed inline content, CSS linear gradients, gradient
text, inline SVG (rasterized), background colors, border-radius, base64 images,
borders, lists, `::before`/`::after` pseudo-elements, RTL text, and hyperlinks.

## Limitations

- External image URLs and `background-image` URLs are **not** converted — inline
  base64 images instead.
- Radial gradients are excluded.
- Animations / transitions are not represented.
- Fonts must be available on the target machine.
- Very complex CSS layouts may lose some positioning precision.

## QA / visual comparison

To check how faithful the conversion is, render both sides and diff them:

```bash
pip install "html-to-pptx[compare]"
html-to-pptx-compare deck.html -o results/
```

This produces side-by-side comparison output under `results/`.

## Tips

- Build the HTML at exactly 1920×1080 per `<section class="slide">`; off-canvas
  content can be clipped or mis-positioned.
- Prefer base64-embedded images so they survive conversion.
- If text reflows differently in PowerPoint, confirm the font is installed on the
  conversion machine — substitution changes metrics.
- For batch/programmatic edits, use the two-stage flow and finish with the
  `python-pptx` API before `prs.save(...)`.
