#!/usr/bin/env python3
"""Reusable native PowerPoint drawing primitives for atomic academic figures.

Provides clean wrappers around python-pptx for:
- Shadow-free rounded/standard shapes, diamonds, pills, ovals
- Native straight arrows, orthogonal polylines, and smooth Bezier curved arrows
- Multi-run text with proper paragraph style inheritance, true newline paragraphs,
  and native OpenXML subscript/superscript baselines
"""

from __future__ import annotations

from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

DEFAULT_SW = 13.333
DEFAULT_SH = 7.5
DEFAULT_FONT = "Arial"


def rgb(hex_str: str) -> RGBColor:
    s = hex_str.lstrip("#")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def strip_shadow(shape) -> None:
    sp = shape._element
    style = sp.find(qn("p:style"))
    if style is not None:
        sp.remove(style)
    spPr = sp.find(qn("p:spPr"))
    if spPr is not None and spPr.find(qn("a:effectLst")) is None:
        etree.SubElement(spPr, qn("a:effectLst"))


def set_dash(line_el, dash_val: str | None) -> None:
    if not dash_val:
        return
    ln = line_el._get_or_add_ln()
    for old in ln.findall(qn("a:prstDash")):
        ln.remove(old)
    el = etree.SubElement(ln, qn("a:prstDash"))
    el.set("val", dash_val)


def set_arrow_ends(line_el, tail: str | None = "triangle", head: str | None = None,
                   w: str = "med", length: str = "med") -> None:
    ln = line_el._get_or_add_ln()
    for tag in ("a:headEnd", "a:tailEnd"):
        for old in ln.findall(qn(tag)):
            ln.remove(old)
    if head:
        el = etree.SubElement(ln, qn("a:headEnd"))
        el.set("type", head)
        el.set("w", w)
        el.set("len", length)
    if tail:
        el = etree.SubElement(ln, qn("a:tailEnd"))
        el.set("type", tail)
        el.set("w", w)
        el.set("len", length)


def set_text_runs(tf, paragraphs, default_size=11, default_color="#1E293B",
                  align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                  margins=(0.04, 0.04, 0.02, 0.02), line_spacing=1.12,
                  word_wrap=True, font_name=DEFAULT_FONT):
    """Populate a text frame with inherited paragraph styles, true newline paragraphs,
    and native OpenXML sub/superscript runs."""
    tf.word_wrap = word_wrap
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])

    expanded = []
    for pspec in paragraphs:
        if isinstance(pspec, dict):
            p_align = pspec.get("align", align)
            p_size = pspec.get("size", default_size)
            p_color = pspec.get("color", default_color)
            p_bold = pspec.get("bold", False)
            p_italic = pspec.get("italic", False)
            p_sa = pspec.get("space_after", None)
            raw_runs = pspec["runs"] if "runs" in pspec else [pspec]
            cur_runs = []
            for rspec in raw_runs:
                txt = str(rspec.get("text", ""))
                parts = txt.split("\n")
                for idx, part in enumerate(parts):
                    if idx > 0:
                        expanded.append((p_align, p_size, p_color, p_bold, p_italic, None, cur_runs))
                        cur_runs = []
                    r_copy = dict(rspec)
                    r_copy["text"] = part
                    cur_runs.append(r_copy)
            expanded.append((p_align, p_size, p_color, p_bold, p_italic, p_sa, cur_runs))
        else:
            for part in str(pspec).split("\n"):
                expanded.append((align, default_size, default_color, False, False, None, [{"text": part}]))

    for pi, (p_align, p_size, p_color, p_bold, p_italic, p_sa, runs) in enumerate(expanded):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = p_align
        if line_spacing:
            p.line_spacing = line_spacing
        if p_sa is not None:
            p.space_after = Pt(p_sa)
        for rspec in runs:
            r = p.add_run()
            r.text = str(rspec.get("text", ""))
            sz = float(rspec.get("size", p_size))
            sub = bool(rspec.get("sub", False))
            sup = bool(rspec.get("sup", False))
            r.font.name = rspec.get("font", font_name)
            r.font.size = Pt(sz * 0.68 if (sub or sup) and "size" not in rspec else sz)
            r.font.bold = bool(rspec.get("bold", p_bold))
            r.font.italic = bool(rspec.get("italic", p_italic))
            r.font.color.rgb = rgb(rspec.get("color", p_color))
            if sub or sup:
                rPr = r._r.get_or_add_rPr()
                rPr.set("baseline", "30000" if sup else "-25000")


def add_box(slide, x, y, w, h, fill="#FFFFFF", line="#334155", lw=1.25,
            shape_type=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, dash=None,
            paragraphs=None, size=11, color="#1E293B", align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE, margins=(0.05, 0.05, 0.03, 0.03),
            line_spacing=1.12, word_wrap=True, font_name=DEFAULT_FONT):
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    strip_shadow(shp)
    if shape_type == MSO_SHAPE.ROUNDED_RECTANGLE and radius is not None:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line and lw > 0:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(lw)
        set_dash(shp.line, dash)
    else:
        shp.line.fill.background()
    if paragraphs is not None:
        set_text_runs(shp.text_frame, paragraphs, default_size=size, default_color=color,
                      align=align, valign=valign, margins=margins,
                      line_spacing=line_spacing, word_wrap=word_wrap, font_name=font_name)
    return shp


def add_textbox(slide, x, y, w, h, paragraphs, size=11, color="#1E293B",
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                margins=(0.02, 0.02, 0.01, 0.01), line_spacing=1.1,
                word_wrap=True, rotated=False, font_name=DEFAULT_FONT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    strip_shadow(tb)
    set_text_runs(tb.text_frame, paragraphs, default_size=size, default_color=color,
                  align=align, valign=valign, margins=margins,
                  line_spacing=line_spacing, word_wrap=word_wrap, font_name=font_name)
    if rotated:
        tb.text_frame._bodyPr.set("vert", "vert270")
    return tb


def add_arrow(slide, x1, y1, x2, y2, color="#334155", lw=1.6, dash=None,
              tail="triangle", head=None, w="med", length="med"):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    strip_shadow(conn)
    conn.line.color.rgb = rgb(color)
    conn.line.width = Pt(lw)
    set_dash(conn.line, dash)
    set_arrow_ends(conn.line, tail=tail, head=head, w=w, length=length)
    return conn


def add_polyline(slide, pts, color="#334155", lw=1.6, dash=None,
                 tail="triangle", head=None, w="med", length="med"):
    fb = slide.shapes.build_freeform(Inches(pts[0][0]), Inches(pts[0][1]))
    fb.add_line_segments([(Inches(px), Inches(py)) for px, py in pts[1:]], close=False)
    shp = fb.convert_to_shape()
    strip_shadow(shp)
    shp.fill.background()
    shp.line.color.rgb = rgb(color)
    shp.line.width = Pt(lw)
    set_dash(shp.line, dash)
    set_arrow_ends(shp.line, tail=tail, head=head, w=w, length=length)
    return shp


def add_curve_arrow(slide, p0, p1, p2, p3, color="#334155", lw=1.6, dash=None,
                    tail="triangle", head=None, w="med", length="med", steps=16):
    """Draw a smooth cubic Bezier arrow as a native editable PowerPoint freeform curve."""
    pts = []
    for i in range(steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = (mt**3) * p0[0] + 3 * (mt**2) * t * p1[0] + 3 * mt * (t**2) * p2[0] + (t**3) * p3[0]
        y = (mt**3) * p0[1] + 3 * (mt**2) * t * p1[1] + 3 * mt * (t**2) * p2[1] + (t**3) * p3[1]
        pts.append((x, y))
    return add_polyline(slide, pts, color=color, lw=lw, dash=dash,
                        tail=tail, head=head, w=w, length=length)


def add_pic(slide, img_path: str | Path, x, y, w=None, h=None):
    kwargs = {}
    if w is not None:
        kwargs["width"] = Inches(w)
    if h is not None:
        kwargs["height"] = Inches(h)
    return slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), **kwargs)


def new_prs(sw: float = DEFAULT_SW, sh: float = DEFAULT_SH) -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(sw)
    prs.slide_height = Inches(sh)
    return prs


def add_blank(prs: Presentation, bg_hex: str = "#FFFFFF"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(bg_hex)
    return slide
