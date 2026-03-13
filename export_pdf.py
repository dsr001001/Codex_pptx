"""
export_pdf.py
=============
Converts a python-pptx .pptx file to PDF by walking every shape on every
slide and re-drawing them with reportlab.

Supports:
  - Filled rectangles / ovals
  - Text boxes and shape text frames (multi-paragraph, multi-run)
  - Font size, bold, italic, colour, alignment
  - Word-wrap inside bounding boxes (via reportlab Paragraph)

Usage:
    python export_pdf.py samples/remote_work.pptx samples/remote_work.pdf
"""

import sys
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

from reportlab.lib.pagesizes import landscape
from reportlab.lib.units import inch
from reportlab.lib.colors import Color, white, black, HexColor
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import Paragraph
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# Slide dimensions in inches
SLIDE_W_IN = 13.33
SLIDE_H_IN = 7.5

EMU_PER_IN = 914400.0


def emu_to_pt(emu):
    return emu / 12700.0


def emu_to_in(emu):
    return emu / EMU_PER_IN


def _rgb_to_rl(rgb: RGBColor) -> Color:
    return Color(rgb.red / 255.0, rgb.green / 255.0, rgb.blue / 255.0)


def _get_fill_color(shape):
    """Return (Color, has_fill) for a shape's fill."""
    try:
        fill = shape.fill
        if fill.type is None:
            return None, False
        ft = str(fill.type)
        if "background" in ft.lower() or fill.type == 5:  # BACKGROUND
            return None, False
        if fill.fore_color and fill.fore_color.rgb:
            return _rgb_to_rl(fill.fore_color.rgb), True
    except Exception:
        pass
    return None, False


def _get_line_color(shape):
    try:
        line = shape.line
        if line and line.color and line.color.rgb:
            return _rgb_to_rl(line.color.rgb)
    except Exception:
        pass
    return None


def _align_to_rl(align):
    if align == PP_ALIGN.CENTER:
        return TA_CENTER
    if align == PP_ALIGN.RIGHT:
        return TA_RIGHT
    if align == PP_ALIGN.JUSTIFY:
        return TA_JUSTIFY
    return TA_LEFT


# ── reportlab coordinate helpers ──────────────────────────────────────────
# reportlab y=0 is at BOTTOM; pptx y=0 is at TOP.

def pptx_to_rl_y(top_emu, height_emu, page_h_in):
    """Convert pptx top+height to reportlab y (bottom of box)."""
    top_in = emu_to_in(top_emu)
    h_in   = emu_to_in(height_emu)
    return (page_h_in - top_in - h_in) * inch


def draw_shape(c: rl_canvas.Canvas, shape, page_h_in: float):
    """Draw a single shape onto the reportlab canvas."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    left   = emu_to_in(shape.left or 0)   * inch
    top_in = emu_to_in(shape.top  or 0)
    width  = emu_to_in(shape.width  or 0) * inch
    height = emu_to_in(shape.height or 0) * inch
    rl_y   = (page_h_in - top_in - emu_to_in(shape.height or 0)) * inch

    fill_color, has_fill = _get_fill_color(shape)
    line_color           = _get_line_color(shape)

    # ── Draw background rectangle / oval ──────────────────────────────
    if has_fill or line_color:
        c.saveState()
        if has_fill:
            c.setFillColor(fill_color)
        else:
            c.setFillColor(Color(0, 0, 0, alpha=0))

        if line_color:
            c.setStrokeColor(line_color)
            c.setLineWidth(0.75)
        else:
            c.setStrokeColor(Color(0, 0, 0, alpha=0))

        shape_type = None
        try:
            shape_type = shape.shape_type
        except Exception:
            pass

        # Oval (circle) = MSO_SHAPE_TYPE 9 in our timeline circles
        if shape_type == 9 or (
            hasattr(shape, 'auto_shape_type') and
            str(getattr(shape, 'auto_shape_type', '')) in ('9', 'OVAL')
        ):
            cx = left + width / 2
            cy = rl_y + height / 2
            c.ellipse(left, rl_y, left + width, rl_y + height,
                      fill=1 if has_fill else 0,
                      stroke=1 if line_color else 0)
        else:
            c.rect(left, rl_y, width, height,
                   fill=1 if has_fill else 0,
                   stroke=1 if line_color else 0)
        c.restoreState()

    # ── Draw text frame ────────────────────────────────────────────────
    if not shape.has_text_frame:
        return

    tf = shape.text_frame
    PAD = 2  # pt internal padding

    # Collect paragraphs
    y_cursor = rl_y + height - PAD  # start near top

    for para in tf.paragraphs:
        if not para.runs and not para.text:
            y_cursor -= 4  # empty line gap
            continue

        # Determine font properties from first run or paragraph defaults
        run_font_size   = None
        run_bold        = False
        run_italic      = False
        run_color       = Color(0.13, 0.13, 0.13)
        run_font_name   = "Helvetica"

        runs_markup = ""
        for run in para.runs:
            fs = run.font.size
            if fs:
                run_font_size = emu_to_pt(fs)
            b  = run.font.bold  if run.font.bold  is not None else para.font.bold
            it = run.font.italic if run.font.italic is not None else para.font.italic
            try:
                if run.font.color and run.font.color.rgb:
                    run_color = _rgb_to_rl(run.font.color.rgb)
            except Exception:
                pass
            txt = run.text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            tag = txt
            if b:
                tag = f"<b>{tag}</b>"
            if it:
                tag = f"<i>{tag}</i>"
            runs_markup += tag

        if not runs_markup:
            # paragraph text only (no runs)
            txt = para.text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            runs_markup = txt

        if not runs_markup.strip():
            y_cursor -= 4
            continue

        # Font size fallback chain
        if run_font_size is None:
            try:
                if para.font.size:
                    run_font_size = emu_to_pt(para.font.size)
            except Exception:
                pass
        if run_font_size is None:
            run_font_size = 14

        # Paragraph-level colour fallback
        try:
            if para.font.color and para.font.color.rgb:
                run_color = _rgb_to_rl(para.font.color.rgb)
        except Exception:
            pass

        # Determine bold/italic for style name
        try:
            pb = para.font.bold
            pi = para.font.italic
        except Exception:
            pb = pi = False

        # Map to Helvetica variants (guaranteed in RL)
        if pb and pi:
            rl_font = "Helvetica-BoldOblique"
        elif pb:
            rl_font = "Helvetica-Bold"
        elif pi:
            rl_font = "Helvetica-Oblique"
        else:
            rl_font = "Helvetica"

        align   = _align_to_rl(para.alignment)
        leading = run_font_size * 1.2

        style = ParagraphStyle(
            name     = "s",
            fontName = rl_font,
            fontSize = run_font_size,
            leading  = leading,
            textColor= run_color,
            alignment= align,
            spaceAfter= 2,
        )

        p = Paragraph(runs_markup, style)
        # Wrap to available width
        avail_w = width - 2 * PAD
        if avail_w <= 0:
            avail_w = width
        pw, ph = p.wrap(avail_w, height)
        draw_y = y_cursor - ph
        if draw_y < rl_y:
            draw_y = rl_y
        p.drawOn(c, left + PAD, draw_y)
        y_cursor = draw_y - 2  # small gap between paragraphs


def slide_to_page(c: rl_canvas.Canvas, slide, page_h_in: float):
    """Render all shapes on a slide to the current canvas page."""
    # Sort shapes by z-order (back to front) — pptx preserves XML order
    for shape in slide.shapes:
        try:
            draw_shape(c, shape, page_h_in)
        except Exception as e:
            pass  # skip shapes that can't be rendered


def pptx_to_pdf(pptx_path: str, pdf_path: str):
    prs = Presentation(pptx_path)

    w_in = prs.slide_width  / EMU_PER_IN
    h_in = prs.slide_height / EMU_PER_IN
    page_size = (w_in * inch, h_in * inch)

    c = rl_canvas.Canvas(pdf_path, pagesize=page_size)

    for i, slide in enumerate(prs.slides):
        slide_to_page(c, slide, h_in)
        c.showPage()
        print(f"  rendered slide {i + 1}/{len(prs.slides)}")

    c.save()
    print(f"Saved PDF: {pdf_path}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python export_pdf.py <input.pptx> <output.pdf>")
        sys.exit(1)
    pptx_to_pdf(sys.argv[1], sys.argv[2])
