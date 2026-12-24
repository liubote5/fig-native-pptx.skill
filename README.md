# fig-native-pptx

**Atomic visual decomposition for building 100% editable, publication-grade academic figures in PowerPoint (`.pptx`).**

An Agent Skill that turns reference figures, system diagrams, technical roadmaps, and architecture schematics into fully editable PowerPoint slides—where every box, card, container, arrow, curve, label, and graphic sprite can be independently selected, dragged, resized, and recolored in Microsoft PowerPoint or Visio.

---

## Why `fig-native-pptx`?

Most AI-to-PPT diagram converters erase text from a raster image and overlay editable text boxes on top of a single flat background PNG. That leaves arrows, boxes, icons, and illustrations locked inside a bitmap—and OCR erasing/inpainting often leaves visible smudges or ghost traces.

`fig-native-pptx` solves this with **three-layer atomic visual decomposition**:

| Layer | What Goes Here | How It Is Built |
| :--- | :--- | :--- |
| **1. Pure Native PPT Vector Layer** | Boxes, cards, dashed containers, pills, diamonds, circles, timelines, axes, gridlines, straight/orthogonal/Bezier arrows, legends, and sub/superscript formulas | Built natively via `python-pptx` shapes, connectors, and OpenXML runs (`scripts/pptx_primitives.py`) |
| **2. Natively Generated Clean Base** *(spatial/3D scenes only)* | Empty 3D ocean/terrain/map cutaways that geometric shapes cannot construct | Generated directly as an empty backdrop (zero text, zero arrows, zero foreground objects)—never OCR-erased or inpainted from a cluttered figure |
| **3. Atomic Transparent Sprites** | Custom physical objects (buildings, towers, ships, drones, islands, terrain peaks, icons) | Each minimal unit generated independently on solid `#FFFFFF`, then converted to a tight-cropped transparent RGBA PNG via border flood-fill (`scripts/extract_rgba_sprites.py`) |

> For pure structural figures (flowcharts, framework loops, neural network architectures, solution encodings), Layer 2 and Layer 3 are skipped completely—producing **100% pure native PowerPoint vector slides**.

---

## Repository Structure

```text
fig-native-pptx/
├── SKILL.md                          # Agent Skill definition & 5-step workflow
├── README.md                         # Project documentation
└── scripts/
    ├── pptx_primitives.py            # Native python-pptx shapes, Bezier arrows & sub/superscript text
    └── extract_rgba_sprites.py       # Border flood-fill RGBA sprite extractor (preserves white fills)
```

---

## Key Features

- **Zero Smudges / Zero Ghost Text**: Enforces clean generation of empty backdrops and isolated sprites rather than cropping or erasing from finished images.
- **White-Fill-Safe Transparency**: `extract_rgba_sprites.py` flood-fills only from image borders so white ship hulls, roofs, cabins, and panels stay opaque while outer backgrounds become transparent.
- **Clean Typography Across PowerPoint & LibreOffice**: `pptx_primitives.py` inherits paragraph styles cleanly into multi-run formulas, supports native OpenXML subscripts/superscripts, strips default shape shadows, and expands `\n` into true paragraphs to prevent alignment drift.
- **Smooth Native Curves**: Includes `add_curve_arrow()` for editable cubic Bezier arrows alongside straight connectors and orthogonal polylines.
- **Visual QA Loop**: Standardizes LibreOffice + `pdftoppm` rendering so every generated slide is visually verified side-by-side against its reference figure.

---

## Quick Start

### 1. Install Dependencies

```bash
pip install python-pptx lxml opencv-python numpy
```

Optional (for automated slide preview rendering during visual QA):
- [LibreOffice](https://www.libreoffice.org/) (`soffice`)
- [Poppler](https://poppler.freedesktop.org/) (`pdftoppm`)

### 2. Extract Transparent Atomic Sprites

```bash
python scripts/extract_rgba_sprites.py raw_sprite.jpg clean_sprite.png --white-thresh 242 --pad 4
```

### 3. Build Native Slides with `pptx_primitives.py`

```python
from pptx_primitives import new_prs, add_blank, add_box, add_curve_arrow, add_pic

prs = new_prs()
slide = add_blank(prs)

add_box(slide, 1.0, 1.0, 3.0, 1.2, fill="#EAF3FA", line="#3B6D96",
        paragraphs=[{"text": "Step 1: Macro Triage", "bold": True, "size": 12}])
add_curve_arrow(slide, (4.0, 1.6), (4.8, 1.2), (5.4, 1.2), (6.2, 1.6), color="#334155")
add_pic(slide, "clean_sprite.png", 6.4, 1.0, w=1.4)

prs.save("figure_editable.pptx")
```

### 4. Use as an Agent Skill

Copy or import this repository (containing `SKILL.md` and `scripts/`) into your AI coding/assistant skill directory, then prompt:

> *"Use `fig-native-pptx` to replicate this reference architecture figure as a fully editable PowerPoint file where every box, arrow, and icon can be dragged independently."*

---

## License

MIT License
