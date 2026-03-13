"""
Presentation Design System
==========================
A python-pptx helper library for creating polished, professional slides.
Enforces consistent typography, spacing, color palettes, and layout patterns.

Usage:
    from design_system import DesignSystem, PALETTES

    ds = DesignSystem(palette="Midnight Executive")
    prs = ds.new_presentation()

    # Slide 1 — title slide (dark)
    ds.add_title_slide(prs, "My Topic", "Subtitle text here")

    # Slide 2 — two-column layout
    ds.add_two_column_slide(prs, "Section Header",
                            left_text="Key insight here...",
                            right_text="Supporting detail...")

    prs.save("output.pptx")
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
import copy

# ---------------------------------------------------------------------------
# Color Palettes
# ---------------------------------------------------------------------------

PALETTES = {
    "Midnight Executive": {
        "primary":   RGBColor(0x1E, 0x27, 0x61),
        "secondary": RGBColor(0xCA, 0xDC, 0xFC),
        "accent":    RGBColor(0xFF, 0xFF, 0xFF),
        "dark_bg":   RGBColor(0x1E, 0x27, 0x61),
        "light_bg":  RGBColor(0xF4, 0xF7, 0xFF),
        "body_text": RGBColor(0x22, 0x22, 0x33),
        "muted":     RGBColor(0x88, 0x88, 0xAA),
    },
    "Forest & Moss": {
        "primary":   RGBColor(0x2C, 0x5F, 0x2D),
        "secondary": RGBColor(0x97, 0xBC, 0x62),
        "accent":    RGBColor(0xF5, 0xF5, 0xF5),
        "dark_bg":   RGBColor(0x1A, 0x3A, 0x1B),
        "light_bg":  RGBColor(0xF2, 0xF7, 0xEE),
        "body_text": RGBColor(0x1A, 0x2E, 0x1A),
        "muted":     RGBColor(0x72, 0x8A, 0x60),
    },
    "Warm Terracotta": {
        "primary":   RGBColor(0xB8, 0x50, 0x42),
        "secondary": RGBColor(0xE7, 0xE8, 0xD1),
        "accent":    RGBColor(0xA7, 0xBE, 0xAE),
        "dark_bg":   RGBColor(0x7A, 0x2E, 0x22),
        "light_bg":  RGBColor(0xFB, 0xF8, 0xF3),
        "body_text": RGBColor(0x2E, 0x1E, 0x1A),
        "muted":     RGBColor(0x9A, 0x85, 0x7A),
    },
    "Ocean Gradient": {
        "primary":   RGBColor(0x06, 0x5A, 0x82),
        "secondary": RGBColor(0x1C, 0x72, 0x93),
        "accent":    RGBColor(0x21, 0x29, 0x5C),
        "dark_bg":   RGBColor(0x02, 0x2B, 0x45),
        "light_bg":  RGBColor(0xEC, 0xF4, 0xF8),
        "body_text": RGBColor(0x0A, 0x1A, 0x2E),
        "muted":     RGBColor(0x5A, 0x8A, 0xA8),
    },
    "Charcoal Minimal": {
        "primary":   RGBColor(0x36, 0x45, 0x4F),
        "secondary": RGBColor(0xF2, 0xF2, 0xF2),
        "accent":    RGBColor(0x21, 0x21, 0x21),
        "dark_bg":   RGBColor(0x1A, 0x22, 0x28),
        "light_bg":  RGBColor(0xF8, 0xF8, 0xF8),
        "body_text": RGBColor(0x22, 0x22, 0x22),
        "muted":     RGBColor(0x80, 0x90, 0x98),
    },
    "Teal Trust": {
        "primary":   RGBColor(0x02, 0x80, 0x90),
        "secondary": RGBColor(0x00, 0xA8, 0x96),
        "accent":    RGBColor(0x02, 0xC3, 0x9A),
        "dark_bg":   RGBColor(0x01, 0x3A, 0x42),
        "light_bg":  RGBColor(0xEC, 0xF8, 0xF7),
        "body_text": RGBColor(0x01, 0x2A, 0x30),
        "muted":     RGBColor(0x50, 0x9A, 0x98),
    },
    "Berry & Cream": {
        "primary":   RGBColor(0x6D, 0x2E, 0x46),
        "secondary": RGBColor(0xA2, 0x67, 0x69),
        "accent":    RGBColor(0xEC, 0xE2, 0xD0),
        "dark_bg":   RGBColor(0x3E, 0x18, 0x28),
        "light_bg":  RGBColor(0xFB, 0xF7, 0xF2),
        "body_text": RGBColor(0x2A, 0x10, 0x18),
        "muted":     RGBColor(0x9A, 0x72, 0x78),
    },
    "Cherry Bold": {
        "primary":   RGBColor(0x99, 0x00, 0x11),
        "secondary": RGBColor(0xFC, 0xF6, 0xF5),
        "accent":    RGBColor(0x2F, 0x3C, 0x7E),
        "dark_bg":   RGBColor(0x55, 0x00, 0x08),
        "light_bg":  RGBColor(0xFE, 0xFB, 0xFA),
        "body_text": RGBColor(0x1A, 0x0A, 0x0A),
        "muted":     RGBColor(0x8A, 0x60, 0x62),
    },
}

# ---------------------------------------------------------------------------
# Canvas constants
# ---------------------------------------------------------------------------

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)
MARGIN   = Inches(0.5)
GAP      = Inches(0.4)
USABLE_W = Inches(12.33)
USABLE_H = Inches(6.5)

# Font names
HEADER_FONT = "Georgia"
BODY_FONT   = "Calibri"

# Typography sizes (pt)
SIZE_TITLE   = 40   # 36-44
SIZE_SECTION = 22   # 20-24
SIZE_BODY    = 15   # 14-16
SIZE_CAPTION = 11   # 10-12
SIZE_STAT    = 66   # 60-72


# ---------------------------------------------------------------------------
# Low-level helpers
# ---------------------------------------------------------------------------

def _blank_slide(prs: Presentation):
    """Add a slide using the blank layout (index 6)."""
    blank_layout = prs.slide_layouts[6]
    return prs.slides.add_slide(blank_layout)


def _rgb(r, g, b) -> RGBColor:
    return RGBColor(r, g, b)


def add_rect(slide, left, top, width, height, fill_color: RGBColor,
             line_color=None):
    """Add a filled rectangle with no line (or optional line)."""
    from pptx.util import Emu
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.dml.color import RGBColor
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE == 1
        left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(0.75)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, left, top, width, height, text,
             font_size=SIZE_BODY, font_name=BODY_FONT,
             color: RGBColor = None, bold=False,
             alignment=PP_ALIGN.LEFT, word_wrap=True,
             italic=False):
    """Add a text box. color defaults to dark body text."""
    if color is None:
        color = RGBColor(0x22, 0x22, 0x22)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    # Zero out internal padding for precise alignment
    tf.margin_left   = Pt(0)
    tf.margin_right  = Pt(0)
    tf.margin_top    = Pt(0)
    tf.margin_bottom = Pt(0)
    p = tf.paragraphs[0]
    p.text = text
    p.font.size  = Pt(font_size)
    p.font.name  = font_name
    p.font.color.rgb = color
    p.font.bold  = bold
    p.font.italic = italic
    p.alignment  = alignment
    return txBox


def add_multiline_text(slide, left, top, width, height, lines: list,
                       font_size=SIZE_BODY, font_name=BODY_FONT,
                       color: RGBColor = None, bold=False,
                       alignment=PP_ALIGN.LEFT, line_spacing_pt=6):
    """Add a textbox with multiple paragraphs. lines = list of strings."""
    if color is None:
        color = RGBColor(0x22, 0x22, 0x22)
    from pptx.util import Pt as _Pt
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.margin_left   = Pt(0)
    tf.margin_right  = Pt(0)
    tf.margin_top    = Pt(0)
    tf.margin_bottom = Pt(0)
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size  = Pt(font_size)
        p.font.name  = font_name
        p.font.color.rgb = color
        p.font.bold  = bold
        p.alignment  = alignment
        p.space_after = Pt(line_spacing_pt)
    return txBox


# ---------------------------------------------------------------------------
# Card helper
# ---------------------------------------------------------------------------

def add_card(slide, left, top, width, height,
             fill_color: RGBColor, title_text: str, body_text: str,
             accent_color: RGBColor = None,
             title_color: RGBColor = None,
             body_color: RGBColor  = None):
    """
    Card = colored rectangle + optional left accent bar + title + body.
    Returns the background shape.
    """
    if title_color is None:
        title_color = RGBColor(0xFF, 0xFF, 0xFF)
    if body_color is None:
        body_color = RGBColor(0xEE, 0xEE, 0xEE)

    bg = add_rect(slide, left, top, width, height, fill_color)

    bar_w = Inches(0.07)
    if accent_color:
        add_rect(slide, left, top, bar_w, height, accent_color)

    inner_left = left + (bar_w + Inches(0.25) if accent_color else Inches(0.25))
    inner_w    = width - Inches(0.5) - (bar_w if accent_color else Inches(0))

    add_text(slide, inner_left, top + Inches(0.2),
             inner_w, Inches(0.45),
             title_text, font_size=SIZE_SECTION, font_name=HEADER_FONT,
             color=title_color, bold=True)

    add_text(slide, inner_left, top + Inches(0.72),
             inner_w, height - Inches(0.95),
             body_text, font_size=SIZE_BODY, font_name=BODY_FONT,
             color=body_color, word_wrap=True)
    return bg


# ---------------------------------------------------------------------------
# DesignSystem class
# ---------------------------------------------------------------------------

class DesignSystem:
    """
    Central object that holds palette + font choices and exposes slide-building
    methods that enforce the design rules from the system prompt.
    """

    def __init__(self, palette: str = "Midnight Executive",
                 header_font: str = HEADER_FONT,
                 body_font: str   = BODY_FONT):
        if palette not in PALETTES:
            raise ValueError(f"Unknown palette '{palette}'. "
                             f"Choose from: {list(PALETTES.keys())}")
        self.c = PALETTES[palette]  # color dict
        self.palette_name  = palette
        self.header_font   = header_font
        self.body_font     = body_font

    # ------------------------------------------------------------------
    # Presentation factory
    # ------------------------------------------------------------------

    def new_presentation(self) -> Presentation:
        prs = Presentation()
        prs.slide_width  = SLIDE_W
        prs.slide_height = SLIDE_H
        return prs

    # ------------------------------------------------------------------
    # Shared slide chrome
    # ------------------------------------------------------------------

    def _dark_bg(self, slide):
        add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, self.c["dark_bg"])

    def _light_bg(self, slide):
        add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, self.c["light_bg"])

    def _slide_title(self, slide, text: str, dark: bool = False):
        color = (self.c["accent"] if dark else self.c["primary"])
        add_text(slide, MARGIN, MARGIN,
                 USABLE_W, Inches(0.75),
                 text, font_size=SIZE_TITLE, font_name=self.header_font,
                 color=color, bold=True, alignment=PP_ALIGN.LEFT)

    def _caption(self, slide, text: str, dark: bool = False):
        color = (self.c["muted"])
        add_text(slide,
                 MARGIN, SLIDE_H - MARGIN - Inches(0.3),
                 USABLE_W, Inches(0.3),
                 text, font_size=SIZE_CAPTION, font_name=self.body_font,
                 color=color, italic=True)

    # ------------------------------------------------------------------
    # Pattern: Title Slide (dark background, centered)
    # ------------------------------------------------------------------

    def add_title_slide(self, prs: Presentation,
                        title: str, subtitle: str = "",
                        caption: str = "") -> object:
        """
        Dark background title slide.  Title centered, large.
        """
        slide = _blank_slide(prs)
        self._dark_bg(slide)

        # Decorative accent bar — left edge
        add_rect(slide,
                 MARGIN, Inches(2.8),
                 Inches(0.12), Inches(1.9),
                 self.c["secondary"])

        # Title
        add_text(slide,
                 MARGIN + Inches(0.3), Inches(2.7),
                 USABLE_W - Inches(0.3), Inches(1.1),
                 title,
                 font_size=48, font_name=self.header_font,
                 color=self.c["accent"], bold=True,
                 alignment=PP_ALIGN.LEFT)

        # Subtitle
        if subtitle:
            add_text(slide,
                     MARGIN + Inches(0.3), Inches(3.9),
                     USABLE_W - Inches(0.3), Inches(0.8),
                     subtitle,
                     font_size=SIZE_SECTION, font_name=self.body_font,
                     color=self.c["secondary"],
                     alignment=PP_ALIGN.LEFT)

        # Caption / date
        if caption:
            self._caption(slide, caption, dark=True)

        return slide

    # ------------------------------------------------------------------
    # Pattern A: Title + 2 columns (text left, visual/text right)
    # ------------------------------------------------------------------

    def add_two_column_slide(self, prs: Presentation,
                             title: str,
                             left_text: str = "",
                             right_text: str = "",
                             left_bullets: list = None,
                             right_is_stat: bool = False,
                             stat_number: str   = "",
                             stat_label: str    = "",
                             caption: str = "") -> object:
        """
        Pattern A — Title + 2 equal columns.
        Set right_is_stat=True to render a big stat in the right column.
        """
        slide = _blank_slide(prs)
        self._light_bg(slide)
        self._slide_title(slide, title)

        col_w  = (USABLE_W - GAP) / 2
        col_top = MARGIN + Inches(0.9)
        col_h   = USABLE_H - Inches(1.0)
        left_x  = MARGIN
        right_x = MARGIN + col_w + GAP

        # Left column — accent card
        add_rect(slide, left_x, col_top, col_w, col_h, self.c["secondary"])
        add_rect(slide, left_x, col_top, Inches(0.08), col_h, self.c["primary"])

        if left_bullets:
            lines = left_bullets
        else:
            lines = [left_text]

        add_multiline_text(slide,
                           left_x + Inches(0.25), col_top + Inches(0.25),
                           col_w - Inches(0.4), col_h - Inches(0.4),
                           lines,
                           font_size=SIZE_BODY, font_name=self.body_font,
                           color=self.c["body_text"])

        # Right column
        if right_is_stat:
            add_rect(slide, right_x, col_top, col_w, col_h, self.c["primary"])
            add_text(slide,
                     right_x + Inches(0.3), col_top + Inches(0.5),
                     col_w - Inches(0.6), Inches(1.6),
                     stat_number,
                     font_size=SIZE_STAT, font_name=self.header_font,
                     color=self.c["accent"], bold=True,
                     alignment=PP_ALIGN.CENTER)
            add_text(slide,
                     right_x + Inches(0.3), col_top + Inches(2.2),
                     col_w - Inches(0.6), col_h - Inches(2.4),
                     stat_label,
                     font_size=SIZE_BODY, font_name=self.body_font,
                     color=self.c["secondary"],
                     alignment=PP_ALIGN.CENTER)
        else:
            add_multiline_text(slide,
                               right_x, col_top + Inches(0.25),
                               col_w, col_h - Inches(0.4),
                               [right_text],
                               font_size=SIZE_BODY, font_name=self.body_font,
                               color=self.c["body_text"])

        if caption:
            self._caption(slide, caption)
        return slide

    # ------------------------------------------------------------------
    # Pattern B: Title + 3 cards in a row
    # ------------------------------------------------------------------

    def add_three_card_slide(self, prs: Presentation,
                             title: str,
                             cards: list,
                             caption: str = "") -> object:
        """
        Pattern B — three horizontal cards.
        cards: list of dicts with keys 'title' and 'body'.
        """
        assert len(cards) == 3, "add_three_card_slide requires exactly 3 cards"
        slide = _blank_slide(prs)
        self._light_bg(slide)
        self._slide_title(slide, title)

        card_w   = (USABLE_W - 2 * GAP) / 3
        card_top = MARGIN + Inches(0.95)
        card_h   = USABLE_H - Inches(1.05)
        colors   = [self.c["primary"], self.c["secondary"], self.c["primary"]]
        t_colors = [self.c["accent"],  self.c["body_text"], self.c["accent"]]
        b_colors = [self.c["secondary"], self.c["body_text"], self.c["secondary"]]

        for i, card_data in enumerate(cards):
            x = MARGIN + i * (card_w + GAP)
            add_card(slide, x, card_top, card_w, card_h,
                     fill_color  = colors[i],
                     title_text  = card_data["title"],
                     body_text   = card_data["body"],
                     accent_color= self.c["accent"] if i % 2 == 0 else self.c["primary"],
                     title_color = t_colors[i],
                     body_color  = b_colors[i])

        if caption:
            self._caption(slide, caption)
        return slide

    # ------------------------------------------------------------------
    # Pattern C: Big stat callout
    # ------------------------------------------------------------------

    def add_stat_slide(self, prs: Presentation,
                       title: str,
                       stat: str,
                       stat_label: str,
                       supporting_points: list = None,
                       caption: str = "") -> object:
        """
        Pattern C — large stat number with context.
        """
        slide = _blank_slide(prs)
        self._light_bg(slide)
        self._slide_title(slide, title)

        top    = MARGIN + Inches(0.95)
        stat_w = Inches(5.5)
        ctx_x  = MARGIN + stat_w + GAP
        ctx_w  = USABLE_W - stat_w - GAP

        # Big stat
        add_rect(slide, MARGIN, top, stat_w, Inches(2.8), self.c["primary"])
        add_text(slide,
                 MARGIN + Inches(0.3), top + Inches(0.2),
                 stat_w - Inches(0.6), Inches(1.8),
                 stat,
                 font_size=SIZE_STAT, font_name=self.header_font,
                 color=self.c["accent"], bold=True,
                 alignment=PP_ALIGN.CENTER)
        add_text(slide,
                 MARGIN + Inches(0.3), top + Inches(2.0),
                 stat_w - Inches(0.6), Inches(0.65),
                 stat_label,
                 font_size=SIZE_SECTION, font_name=self.body_font,
                 color=self.c["secondary"],
                 alignment=PP_ALIGN.CENTER)

        # Context text beside stat
        if supporting_points:
            add_multiline_text(slide,
                               ctx_x, top,
                               ctx_w, Inches(2.8),
                               supporting_points,
                               font_size=SIZE_BODY, font_name=self.body_font,
                               color=self.c["body_text"])

        # Supporting detail row below
        row_top = top + Inches(3.1)
        row_h   = USABLE_H - (row_top - MARGIN) - Inches(0.15)
        if row_h > Inches(0.4) and supporting_points and len(supporting_points) > 3:
            extra = supporting_points[3:]
            add_rect(slide, MARGIN, row_top, USABLE_W, row_h, self.c["secondary"])
            add_multiline_text(slide,
                               MARGIN + Inches(0.25), row_top + Inches(0.15),
                               USABLE_W - Inches(0.5), row_h - Inches(0.25),
                               extra,
                               font_size=SIZE_BODY, font_name=self.body_font,
                               color=self.c["body_text"])

        if caption:
            self._caption(slide, caption)
        return slide

    # ------------------------------------------------------------------
    # Pattern D: Title + 2×2 grid
    # ------------------------------------------------------------------

    def add_grid_slide(self, prs: Presentation,
                       title: str,
                       blocks: list,
                       caption: str = "") -> object:
        """
        Pattern D — 2×2 grid of content blocks.
        blocks: list of 4 dicts with keys 'title' and 'body'.
        """
        assert len(blocks) == 4, "add_grid_slide requires exactly 4 blocks"
        slide = _blank_slide(prs)
        self._light_bg(slide)
        self._slide_title(slide, title)

        cell_w = (USABLE_W - GAP) / 2
        cell_h = (USABLE_H - Inches(1.05) - GAP) / 2
        top0   = MARGIN + Inches(0.95)

        positions = [
            (MARGIN,          top0),
            (MARGIN + cell_w + GAP, top0),
            (MARGIN,          top0 + cell_h + GAP),
            (MARGIN + cell_w + GAP, top0 + cell_h + GAP),
        ]
        fills = [
            self.c["primary"],   self.c["secondary"],
            self.c["secondary"], self.c["primary"],
        ]
        t_colors = [
            self.c["accent"], self.c["body_text"],
            self.c["body_text"], self.c["accent"],
        ]
        b_colors = [
            self.c["secondary"], self.c["body_text"],
            self.c["body_text"], self.c["secondary"],
        ]

        for i, blk in enumerate(blocks):
            x, y = positions[i]
            add_card(slide, x, y, cell_w, cell_h,
                     fill_color  = fills[i],
                     title_text  = blk["title"],
                     body_text   = blk["body"],
                     accent_color= self.c["accent"] if i in (0, 3) else self.c["primary"],
                     title_color = t_colors[i],
                     body_color  = b_colors[i])

        if caption:
            self._caption(slide, caption)
        return slide

    # ------------------------------------------------------------------
    # Pattern E: Half-bleed panel + content
    # ------------------------------------------------------------------

    def add_half_bleed_slide(self, prs: Presentation,
                             title: str,
                             body_lines: list,
                             panel_label: str = "",
                             caption: str = "") -> object:
        """
        Pattern E — full-height colored panel on the left,
        title + body text on the right.
        """
        slide = _blank_slide(prs)
        self._light_bg(slide)

        panel_w = Inches(5.0)
        add_rect(slide, 0, 0, panel_w, SLIDE_H, self.c["primary"])

        # Optional label inside panel
        if panel_label:
            add_text(slide,
                     Inches(0.3), Inches(3.0),
                     panel_w - Inches(0.6), Inches(1.5),
                     panel_label,
                     font_size=SIZE_SECTION, font_name=self.header_font,
                     color=self.c["secondary"], bold=True,
                     alignment=PP_ALIGN.LEFT)

        # Right side title
        rx = panel_w + GAP
        rw = SLIDE_W - rx - MARGIN
        add_text(slide,
                 rx, MARGIN + Inches(0.5),
                 rw, Inches(0.85),
                 title,
                 font_size=SIZE_TITLE, font_name=self.header_font,
                 color=self.c["primary"], bold=True)

        add_multiline_text(slide,
                           rx, MARGIN + Inches(1.5),
                           rw, USABLE_H - Inches(1.5),
                           body_lines,
                           font_size=SIZE_BODY, font_name=self.body_font,
                           color=self.c["body_text"],
                           line_spacing_pt=8)

        if caption:
            self._caption(slide, caption)
        return slide

    # ------------------------------------------------------------------
    # Pattern F: Timeline / process flow
    # ------------------------------------------------------------------

    def add_timeline_slide(self, prs: Presentation,
                           title: str,
                           steps: list,
                           caption: str = "") -> object:
        """
        Pattern F — horizontal process timeline.
        steps: list of dicts with keys 'number' (optional), 'title', 'body'.
        Up to 5 steps recommended.
        """
        slide = _blank_slide(prs)
        self._light_bg(slide)
        self._slide_title(slide, title)

        n        = len(steps)
        step_w   = (USABLE_W - (n - 1) * GAP) / n
        step_top = MARGIN + Inches(1.1)
        step_h   = USABLE_H - Inches(1.2)
        circ_r   = Inches(0.35)

        for i, step in enumerate(steps):
            x = MARGIN + i * (step_w + GAP)

            # Card background
            fill = self.c["primary"] if i % 2 == 0 else self.c["secondary"]
            t_col = self.c["accent"]  if i % 2 == 0 else self.c["body_text"]
            b_col = self.c["secondary"] if i % 2 == 0 else self.c["body_text"]
            add_rect(slide, x, step_top, step_w, step_h, fill)

            # Circle number at top
            cx = x + step_w / 2 - circ_r
            cy = step_top + Inches(0.15)
            circ = slide.shapes.add_shape(9, cx, cy, circ_r * 2, circ_r * 2)
            circ.fill.solid()
            circ.fill.fore_color.rgb = (
                self.c["accent"] if i % 2 == 0 else self.c["primary"]
            )
            circ.line.fill.background()
            num_color = (
                self.c["primary"] if i % 2 == 0 else self.c["accent"]
            )
            add_text(slide,
                     cx, cy,
                     circ_r * 2, circ_r * 2,
                     step.get("number", str(i + 1)),
                     font_size=16, font_name=self.header_font,
                     color=num_color, bold=True,
                     alignment=PP_ALIGN.CENTER)

            # Step title
            add_text(slide,
                     x + Inches(0.15), step_top + Inches(0.9),
                     step_w - Inches(0.3), Inches(0.55),
                     step["title"],
                     font_size=SIZE_SECTION, font_name=self.header_font,
                     color=t_col, bold=True)

            # Step body
            add_text(slide,
                     x + Inches(0.15), step_top + Inches(1.5),
                     step_w - Inches(0.3), step_h - Inches(1.6),
                     step["body"],
                     font_size=SIZE_BODY, font_name=self.body_font,
                     color=b_col, word_wrap=True)

            # Connector arrow between steps
            if i < n - 1:
                ax = x + step_w + Inches(0.05)
                ay = step_top + step_h / 2 - Inches(0.05)
                add_text(slide, ax, ay, GAP - Inches(0.05), Inches(0.25),
                         "→",
                         font_size=20, font_name=self.body_font,
                         color=self.c["primary"], bold=True,
                         alignment=PP_ALIGN.CENTER)

        if caption:
            self._caption(slide, caption)
        return slide

    # ------------------------------------------------------------------
    # Conclusion slide (dark, mirrors title)
    # ------------------------------------------------------------------

    def add_conclusion_slide(self, prs: Presentation,
                             heading: str,
                             takeaways: list,
                             cta: str = "") -> object:
        """
        Dark conclusion slide.  Heading + bulleted takeaways + optional CTA.
        """
        slide = _blank_slide(prs)
        self._dark_bg(slide)

        # Accent bar
        add_rect(slide, MARGIN, Inches(1.4), Inches(0.12), Inches(4.6),
                 self.c["secondary"])

        # Heading
        add_text(slide,
                 MARGIN + Inches(0.3), Inches(1.3),
                 USABLE_W - Inches(0.3), Inches(0.9),
                 heading,
                 font_size=SIZE_TITLE, font_name=self.header_font,
                 color=self.c["accent"], bold=True)

        # Takeaways
        add_multiline_text(slide,
                           MARGIN + Inches(0.3), Inches(2.3),
                           USABLE_W - Inches(0.3), Inches(3.5),
                           ["• " + t for t in takeaways],
                           font_size=SIZE_BODY, font_name=self.body_font,
                           color=self.c["secondary"],
                           line_spacing_pt=10)

        # CTA
        if cta:
            add_rect(slide,
                     MARGIN + Inches(0.3), Inches(6.0),
                     Inches(6.0), Inches(0.8),
                     self.c["secondary"])
            add_text(slide,
                     MARGIN + Inches(0.6), Inches(6.1),
                     Inches(5.5), Inches(0.6),
                     cta,
                     font_size=SIZE_SECTION, font_name=self.header_font,
                     color=self.c["primary"], bold=True)

        return slide
