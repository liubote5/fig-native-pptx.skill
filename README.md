# fig-native-pptx

**End-to-end academic figure generation & atomic visual decomposition for building 100% editable, publication-grade PowerPoint (`.pptx`) diagrams.**

An Agent Skill that takes you all the way from a paper draft, design note, or rough sketch—first generating and locking a publication-grade reference visual, then rebuilding it into fully editable PowerPoint slides where every box, card, container, arrow, curve, label, and graphic sprite can be independently selected, dragged, resized, and recolored in Microsoft PowerPoint or Visio.

---

## End-to-End Workflow

```text
Paper / Notes / Rough Sketch
        │
        ▼  Step 0 (skip if reference image already exists)
Generate 16:9 Reference Blueprint(s) & Lock Layout with User
        │
        ▼  Step 1–2: Atomic Visual Decomposition
  ┌─────┴──────────────────────┬──────────────────────────┐
  ▼                            ▼                          ▼
Pure Native PPT Vectors    Clean Empty Base Layer     Isolated Atomic Sprites
(boxes, arrows, curves,    (natively generated,       (each unit on #FFFFFF ->
 diamonds, sub/sup math)    zero text/objects)         flood-fill RGBA PNG)
  └─────┬──────────────────────┴──────────────────────────┘
        ▼  Step 3–5: Assemble PPTX -> LibreOffice Visual QA -> Deliver
```

---

## Why `fig-native-pptx`?

Most AI-to-PPT diagram converters erase text from a raster image and overlay editable text boxes on top of a single flat background PNG. That leaves arrows, boxes, icons, and illustrations locked inside a bitmap—and OCR erasing/inpainting often leaves visible smudges or ghost traces.

`fig-native-pptx` solves this with **three-layer atomic visual decomposition**:

| Layer | What Goes Here | How It Is Built |
| :--- | :--- | :--- |
| **1. Pure Native PPT Vector Layer** *(abstract structure & geometry)* | Boxes, cards, dashed containers, pills, diamonds, circles, timelines, axes, gridlines, straight/orthogonal/Bezier route arrows, conflict zones, legends, sub/superscript formulas, and flat 2D road/lane geometry | Built natively via `python-pptx` shapes, connectors, and OpenXML runs (`scripts/pptx_primitives.py`) |
| **2. Natively Generated Clean Base** *(3D / 2.5D spatial scenes only)* | Empty 3D/2.5D ocean, terrain, map, or perspective road backdrops that flat shapes cannot construct | Generated directly as an empty backdrop (zero text, zero arrows, zero foreground objects)—never OCR-erased or inpainted from a cluttered figure |
| **3. Atomic Transparent Sprites** *(all real-world physical entities)* | Recognizable physical objects: vehicles (cars, trucks, ships, drones), infrastructure (traffic lights, RSUs, towers, buildings), terrain peaks, islands, and operators | Generated as 1–2 canonical sprites per entity type on solid `#FFFFFF`, converted to transparent RGBA PNG via border flood-fill (`scripts/extract_rgba_sprites.py`), and reused via rotation (`shape.rotation`) or horizontal flipping (`--flip-h`) |

> For pure structural figures (flowcharts, framework loops, neural network architectures, solution encodings), Layer 2 and Layer 3 are skipped completely—producing **100% pure native PowerPoint vector slides**.

---

## Repository Structure

```text
fig-native-pptx/
├── SKILL.md                          # Agent Skill definition & end-to-end workflow
├── README.md                         # Project documentation
└── scripts/
    ├── pptx_primitives.py            # Native python-pptx shapes, Bezier arrows & sub/superscript text
    └── extract_rgba_sprites.py       # Border flood-fill RGBA sprite extractor (preserves white fills)
```

---

## Key Features

- **Concept-to-Reference-to-PPT**: Starts directly from papers, specs, or sketches by generating clean `16:9` reference visuals for approval before atomic reconstruction (or starts directly from an existing reference image).
- **Semantic Entity Routing & Pre-Build Table**: Routes every element by semantic type (abstract geometry -> native PPT; real-world physical entities -> transparent PNG sprites) with a mandatory 3-layer routing table and label-free recognition check before building.
- **Canonical Sprite Reuse**: Generates 1–2 base sprites per entity type (e.g., ego vs. surrounding vehicles) and reuses them cleanly across multi-agent scenes via native PowerPoint rotation (`shape.rotation`) or horizontal mirroring (`--flip-h`).
- **Zero Smudges / Zero Ghost Text**: Enforces clean generation of empty backdrops and isolated sprites rather than cropping or erasing from finished images.
- **White-Fill-Safe Transparency**: `extract_rgba_sprites.py` flood-fills only from image borders so white hulls, car roofs, cabins, and panels stay opaque while outer backgrounds become transparent.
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

- **From scratch**: *"Use `fig-native-pptx` to design a system overview figure from my paper draft, show me the reference visual first, and then build it as a fully editable PowerPoint file."*
- **From a reference image**: *"Use `fig-native-pptx` to replicate this reference architecture figure as a fully editable PowerPoint file where every box, arrow, and icon can be dragged independently."*

---

## License

MIT License
