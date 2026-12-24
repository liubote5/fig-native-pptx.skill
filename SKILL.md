---
name: fig-native-pptx
description: Design, generate, and replicate publication-grade academic figures, system diagrams, technical roadmaps, and schematics as fully editable PowerPoint (.pptx) files using a two-stage workflow: first generating and locking a reference visual when starting from paper drafts or ideas, then rebuilding it via atomic visual decomposition with native PPT shapes, a natively generated empty base layer, and independently generated transparent PNG sprites. Use when the user wants editable PowerPoint or Visio figures from scratch or from a reference image where every box, arrow, line, label, icon, and graphic element must be independently selectable and draggable.
---
# fig-native-pptx

Build fully editable academic paper figures in PowerPoint (`.pptx`) end-to-end: when no reference image exists yet, first design and generate a clean reference visual from the user's paper or design notes for layout approval; then rebuild the approved figure by decomposing it into its smallest visual units (native PowerPoint vector shapes and arrows, a freshly generated empty base layer only when a 3D or spatial scene is required, and independently generated transparent-background RGBA PNG sprites).

## When to Use

- The user wants publication-grade academic figures created from scratch (from a paper draft, Markdown spec, code repo, or rough sketch) and delivered as fully editable PowerPoint (`.pptx`) or Visio-compatible files.
- The user already has a reference figure and wants to replicate it in PowerPoint so every box, card, container, arrow, label, and graphic can be dragged, resized, or recolored individually.
- A prior OCR-erase or flat-background conversion left uneditable arrows, smudged inpainting artifacts, ghost text, or immovable graphic elements.

## Core Decomposition Principle

Before building the `.pptx`, audit the approved reference figure and classify every visual element into one of three layers:

1. **Pure Native PPT Layer (default for everything structural)**: All titles, subtitles, callout cards, rounded rectangles, dashed containers, pills, decision diamonds, circles, timelines, coordinate axes, gridlines, straight connectors, orthogonal polylines, smooth curved Bezier arrows, legend entries, and mathematical formulas with native subscript/superscript runs. If PowerPoint can draw it natively, do NOT render it as a raster image.
2. **Natively Generated Clean Base Layer (only when a spatial/3D/map scene exists)**: When a figure requires a 3D cutaway, terrain, or spatial backdrop that geometric shapes cannot construct, generate a brand-new, natively empty backdrop directly with the image generation tool (using the reference only for perspective and visual style) with explicit constraints for zero text, zero labels, zero arrows, zero pins, and zero movable foreground objects. Never crop, OCR-erase, or inpaint text/objects off a cluttered finished figure, because erasing always leaves visible smudges and ghost traces. Skip this layer entirely for flowcharts, framework loops, neural network diagrams, and encoding schematics (make those 100% pure native PPT).
3. **Independently Generated Atomic Sprite Layer (topmost draggable units)**: For every custom physical object or illustration that native PPT shapes cannot cleanly represent (such as buildings, antenna towers, ships, drones, vehicles, instruments, individual islands, or terrain peaks), generate each minimal unit individually on a pure solid `#FFFFFF` background rather than cropping it out of a finished scene. Convert each isolated sprite to a tight-cropped RGBA PNG with transparent outer background, and place it as its own independent picture shape on top of the base layer.

## Workflow

### Step 0: Reference Figure Generation (Skip if Reference Image Already Provided)

When starting from a paper draft, design document, text prompt, or rough sketch without a finalized reference visual:

1. **Extract Grounded Content**: Read the user's source files and lock exact terminology, variable symbols, constraints, module names, and data flow. Never invent domain parameters or labels.
2. **Choose Visual Archetype and Style**: Select a clean `16:9` publication layout matching the figure's role (e.g., 3D isometric system cutaway with bottom callout cards, multi-block dashed technical roadmap, dual-fidelity closed-loop framework, two-panel architecture diagram, multi-branch encoding schematic, or elevation profile). If the user wants to compare styles, generate 2 to 3 distinct style candidates first.
3. **Generate Reference Draft(s)**: Use image generation (`16:9`, crisp academic vector illustration style, pure `#FFFFFF` background, high-contrast readable labels, exact verified English or target-language text) to produce the full visual blueprint.
4. **Confirm Layout Before Atomic Rebuild**: Show the generated reference image(s) to the user and verify layout, wording, symbols, and style. Revise the reference if needed; only proceed to Step 1 once the reference composition is locked.

### Step 1: Atomic Inventory

Inspect the locked reference image and write a brief layer inventory before building:

- List the **Clean Base Layer** (none for pure vector diagrams, or exact minimal empty spatial backdrop to generate from scratch).
- List every **Atomic Sprite** (each physical object/icon to generate individually on `#FFFFFF` and convert to a transparent PNG).
- List every **Native PPT Group** (containers, nodes, straight/orthogonal/curved arrows, markers, legends, textboxes).

### Step 2: Generate Clean Base and Atomic Sprites

- For a spatial/3D base, generate a clean empty backdrop directly with zero text, zero arrows, zero markers, and zero foreground objects.
- For each atomic sprite, generate an isolated single-object illustration matching the figure's line weight and color palette, centered with generous margin on a pure solid `#FFFFFF` background with no water, no ground shadow, and no text.
- Run `scripts/extract_rgba_sprites.py` on each generated sprite (and the outer border of the 3D base if needed) to flood-fill remove only the exterior white background while preserving interior white fills (such as ship hulls, roofs, or white panels), anti-alias 1-pixel edges, and tight-crop to RGBA PNG:

```bash
python3 scripts/extract_rgba_sprites.py input.jpg output_sprite.png --white-thresh 242 --pad 4
```

### Step 3: Assemble Native PowerPoint Slides

Build the slide programmatically with `python-pptx` using `scripts/pptx_primitives.py`:

- Use widescreen `13.333 x 7.5 in` (`16:9`) canvas with a clean solid `#FFFFFF` background and a consistent sans-serif font (`Arial` or `Calibri`) so metrics match across PowerPoint and LibreOffice.
- Draw layers in strict bottom-to-top z-order:
  1. Natively generated clean empty base image (if any)
  2. Atomic background/terrain sprites (e.g., individual islands, mountain peaks)
  3. Native vector containers, axes, gridlines, and sea/zone fills
  4. Native straight (`add_arrow`), orthogonal (`add_polyline`), and smooth curved Bezier (`add_curve_arrow`) arrows
  5. Atomic foreground sprites (e.g., buildings, towers, vehicles, drones)
  6. Native pins, markers, badges, and editable textboxes
- Format all mathematical symbols, subscripts, and superscripts with native OpenXML runs (`sub=True` / `sup=True`) rather than flattened Unicode approximations when clarity matters.
- Use `set_text_runs` from `scripts/pptx_primitives.py` so paragraph-level font size, color, and bold styles inherit cleanly into multi-run paragraphs and `\n` expands into true PowerPoint paragraphs (preventing misalignment in LibreOffice and PowerPoint).

### Step 4: Visual QA and Iterative Polish Loop

Never deliver a `.pptx` without rendering and visually inspecting every slide against its reference figure:

1. Convert the `.pptx` to PDF via headless LibreOffice and rasterize to PNGs with `pdftoppm`:

```bash
HOME=/tmp TMPDIR=/tmp soffice --headless -env:UserInstallation=file:///tmp/lo_profile \
  --convert-to pdf --outdir previews output.pptx
pdftoppm -png -r 140 previews/output.pdf previews/slide
```

2. Visually inspect every rendered `slide-N.png` side by side with the locked reference image. Check specifically for:
   - Text wrapping awkwardly inside diamonds, pills, or narrow headers (fix by widening the shape, zeroing internal margins, and setting `word_wrap=False` on tight badges).
   - Lines or arrows crossing through text labels (fix by nudging the label or placing a borderless white-filled box behind the label drawn after the arrows).
   - Opaque white boxes around sprites, stray artifacts, or duplicate overlapping textboxes.
   - Misaligned arrow endpoints or clipped text near slide margins.
3. Patch the builder script, re-render, and re-verify every modified slide until zero defects remain.

### Step 5: Deliver Editable Files

- Deliver both individual single-slide `.pptx` files (one per figure for easy insertion into manuscripts) and an optional combined multi-slide `.pptx` deck.
- Confirm to the user which layers are pure native PPT vectors and which custom graphic units are independently generated transparent PNGs.

## Gotchas

- **Lock the reference before decomposing**: Do not jump straight to coding PowerPoint coordinates when the visual design is still undecided; generating a `16:9` reference blueprint first catches layout and symbol issues early.
- **Never erase or crop from a cluttered finished figure**: OCR-erasing or inpainting a populated diagram leaves blurred patches and ghost text, and cropping foreground sprites out of a finished figure drags along overlapping arrows or background colors. Always generate the empty base and each atomic sprite cleanly on their own.
- **Preserving white interior fills**: Never use global color-key transparency (`pixel == white -> alpha 0`) on technical sprites, because it punches holes inside white buildings, hulls, and roofs. Always flood-fill from image borders only.
- **Paragraph style inheritance in `python-pptx`**: If a paragraph dictionary defines `"runs"` alongside paragraph-level `"size"`, `"color"`, or `"bold"`, explicitly pass those defaults down to each run; otherwise runs silently fall back to PowerPoint's default text styling.
- **Soft line breaks (`\n`)**: Embedding `\n` inside a single `run.text` creates `<a:br/>` soft breaks that frequently misalign centered or right-aligned multi-line labels in LibreOffice. Always split `\n` into separate paragraphs.
- **Diamond and small-pill text clipping**: PowerPoint's default text frame margins shrink the usable text box inside diamonds (`MSO_SHAPE.DIAMOND`). Set `margins=(0, 0, 0, 0)` and `word_wrap=False` on compact decision diamonds and badges.
- **Quantitative plots**: Keep pixel-exact data charts (Pareto fronts, route plots, scatter plots) as clean high-DPI independent PNGs or native PowerPoint charts rather than redrawing data points manually as freeform shapes.
