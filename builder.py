"""
builder.py
Takes refined JSON + Welspun template PPT and builds the output deck.

Template layout map (must match create_template.py):
  0 = Title Slide
  1 = Section Header
  2 = Content / Bullets
  3 = Table Slide
  4 = Closing Slide

Strategy:
  - We build a FRESH presentation (not modifying the template directly)
  - We use the template as a visual reference to replicate the design on new slides
  - Each slide type is rendered by a dedicated function that draws shapes/text

This avoids python-pptx placeholder index mismatches and ensures clean output.
"""

import os
import json
import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


# Welspun brand colours (must match create_template.py)
NAVY = RGBColor(0x00, 0x33, 0x66)
GOLD = RGBColor(0xC9, 0xA8, 0x4C)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)
DARK_GREY = RGBColor(0x33, 0x33, 0x33)
BULLET_BLUE = RGBColor(0x00, 0x33, 0x66)

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


# ── Shape helpers ────────────────────────────────────────────────────────────

def _fill_solid(shape, color):
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_rect(slide, left, top, width, height, color):
    from pptx.util import Emu
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    _fill_solid(shape, color)
    shape.line.fill.background()
    return shape


def _add_textbox(slide, left, top, width, height, text, font_size,
                 bold=False, font_color=WHITE, align=PP_ALIGN.LEFT,
                 wrap=True, italic=False):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = font_color
    return txBox


def _add_footer(slide, slide_number=None):
    """Add gold footer line and optional slide number."""
    _add_rect(slide, 0, Inches(7.1), SLIDE_W, Inches(0.04), GOLD)
    if slide_number is not None:
        _add_textbox(slide, Inches(12.0), Inches(7.15), Inches(1.1), Inches(0.3),
                     str(slide_number),
                     font_size=9, bold=False, font_color=GOLD, align=PP_ALIGN.RIGHT)


def _add_header_band(slide, title_text, font_size=24):
    """Navy header band with white title text."""
    _add_rect(slide, 0, 0, SLIDE_W, Inches(1.2), NAVY)
    _add_rect(slide, 0, Inches(1.2), SLIDE_W, Inches(0.05), GOLD)
    _add_textbox(slide, Inches(0.5), Inches(0.15), Inches(11.5), Inches(0.9),
                 title_text, font_size=font_size, bold=True,
                 font_color=WHITE, align=PP_ALIGN.LEFT)


# ── Slide renderers ──────────────────────────────────────────────────────────

def render_title_slide(slide, slide_data, slide_num):
    """Render a title slide."""
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    _add_rect(slide, 0, Inches(4.8), SLIDE_W, Inches(0.06), GOLD)

    _add_textbox(slide, Inches(0.6), Inches(0.4), Inches(8), Inches(0.5),
                 "WELSPUN CORP LTD  |  PIPE DIVISION",
                 font_size=11, bold=False, font_color=GOLD)

    # Title
    title = slide_data.get("title", "Presentation Title")
    _add_textbox(slide, Inches(0.6), Inches(1.6), Inches(11.5), Inches(2.4),
                 title, font_size=30, bold=True, font_color=WHITE,
                 align=PP_ALIGN.LEFT, wrap=True)

    # Subtitle
    subtitle = slide_data.get("subtitle") or ""
    if subtitle:
        _add_textbox(slide, Inches(0.6), Inches(4.1), Inches(9), Inches(0.8),
                     subtitle, font_size=16, bold=False, font_color=GOLD)

    _add_textbox(slide, Inches(10.2), Inches(6.8), Inches(2.9), Inches(0.4),
                 "May 2026  |  Internal", font_size=9,
                 font_color=LIGHT_GREY, align=PP_ALIGN.RIGHT)


def render_section_slide(slide, slide_data, slide_num):
    """Render a section header slide."""
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, WHITE)
    _add_rect(slide, 0, 0, Inches(4.2), SLIDE_H, NAVY)
    _add_rect(slide, Inches(4.15), 0, Inches(0.06), SLIDE_H, GOLD)

    _add_textbox(slide, Inches(0.4), Inches(2.3), Inches(3.4), Inches(0.5),
                 "SECTION", font_size=10, bold=False, font_color=GOLD)

    title = slide_data.get("title", "Section")
    _add_textbox(slide, Inches(0.4), Inches(2.9), Inches(3.4), Inches(1.8),
                 title, font_size=26, bold=True, font_color=WHITE,
                 align=PP_ALIGN.LEFT, wrap=True)

    subtitle = slide_data.get("subtitle") or ""
    if subtitle:
        _add_textbox(slide, Inches(4.6), Inches(2.9), Inches(8.3), Inches(1.4),
                     subtitle, font_size=18, bold=False, font_color=DARK_GREY,
                     align=PP_ALIGN.LEFT, wrap=True)

    _add_textbox(slide, Inches(0.4), Inches(6.8), Inches(3), Inches(0.4),
                 "WELSPUN CORP LTD", font_size=9, bold=False, font_color=GOLD)

    _add_textbox(slide, Inches(12.0), Inches(6.8), Inches(1.1), Inches(0.4),
                 str(slide_num), font_size=9, font_color=GOLD, align=PP_ALIGN.RIGHT)


def render_content_slide(slide, slide_data, slide_num):
    """Render a content/bullets slide."""
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, WHITE)
    _add_header_band(slide, slide_data.get("title", ""), font_size=22)

    bullets = slide_data.get("bullets", [])

    if bullets:
        # Calculate vertical spacing
        body_top = Inches(1.4)
        body_height = Inches(5.5)
        line_spacing = min(Inches(0.9), body_height / max(len(bullets), 1))

        for i, bullet in enumerate(bullets):
            y = body_top + i * line_spacing

            # Gold bullet dot
            _add_rect(slide, Inches(0.4), y + Inches(0.18),
                      Inches(0.12), Inches(0.12), GOLD)

            # Bullet text
            _add_textbox(slide, Inches(0.65), y, Inches(12.2), line_spacing,
                         bullet, font_size=15, bold=False,
                         font_color=DARK_GREY, wrap=True)
    else:
        _add_textbox(slide, Inches(0.5), Inches(1.5), Inches(12.3), Inches(5.5),
                     "(No content)", font_size=14, bold=False,
                     font_color=LIGHT_GREY, italic=True)

    _add_footer(slide, slide_number=slide_num)


def render_table_slide(slide, slide_data, slide_num):
    """Render a table slide."""
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor

    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, WHITE)
    _add_header_band(slide, slide_data.get("title", "Data Table"), font_size=22)

    tbl_data = slide_data.get("table")

    if tbl_data and tbl_data.get("headers"):
        headers = tbl_data["headers"]
        rows = tbl_data.get("rows", [])

        num_cols = len(headers)
        num_rows = len(rows)
        total_rows = 1 + num_rows  # header + data

        # Table dimensions
        tbl_left = Inches(0.5)
        tbl_top = Inches(1.5)
        tbl_width = Inches(12.3)
        tbl_height = min(Inches(5.5), Inches(0.45) * total_rows)

        table = slide.shapes.add_table(total_rows, num_cols,
                                       tbl_left, tbl_top,
                                       tbl_width, tbl_height).table

        # Column widths: equal distribution
        col_width = tbl_width // num_cols
        for col in table.columns:
            col.width = col_width

        # Header row
        for col_idx, header_text in enumerate(headers):
            cell = table.cell(0, col_idx)
            cell.text = header_text
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY

            tf = cell.text_frame
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                run.font.bold = True
                run.font.size = Pt(12)
                run.font.color.rgb = WHITE

        # Data rows
        for row_idx, row_data in enumerate(rows):
            # Alternate row shading
            bg_color = LIGHT_GREY if row_idx % 2 == 0 else WHITE
            for col_idx, cell_text in enumerate(row_data[:num_cols]):
                cell = table.cell(row_idx + 1, col_idx)
                cell.text = str(cell_text)
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg_color

                tf = cell.text_frame
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER if col_idx > 0 else PP_ALIGN.LEFT
                for run in p.runs:
                    run.font.size = Pt(11)
                    run.font.color.rgb = DARK_GREY

    else:
        _add_textbox(slide, Inches(0.5), Inches(2.0), Inches(12.3), Inches(4),
                     "(No table data available)", font_size=14,
                     font_color=LIGHT_GREY, italic=True)

    _add_footer(slide, slide_number=slide_num)


def render_closing_slide(slide, slide_data, slide_num):
    """Render the closing/thank-you slide."""
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    _add_rect(slide, 0, Inches(2.5), SLIDE_W, Inches(0.06), GOLD)
    _add_rect(slide, 0, Inches(5.0), SLIDE_W, Inches(0.06), GOLD)

    _add_textbox(slide, 0, Inches(2.8), SLIDE_W, Inches(1.5),
                 slide_data.get("title", "Thank You"),
                 font_size=48, bold=True, font_color=WHITE,
                 align=PP_ALIGN.CENTER)

    subtitle = slide_data.get("subtitle", "")
    if subtitle:
        _add_textbox(slide, Inches(1.5), Inches(4.5), Inches(10.33), Inches(0.8),
                     subtitle, font_size=14, bold=False,
                     font_color=GOLD, align=PP_ALIGN.CENTER)

    _add_textbox(slide, Inches(3), Inches(6.2), Inches(7.33), Inches(0.6),
                 "For queries: operations@welspun.com",
                 font_size=11, bold=False, font_color=LIGHT_GREY,
                 align=PP_ALIGN.CENTER)


# ── Slide type dispatch ──────────────────────────────────────────────────────

RENDERERS = {
    "title": render_title_slide,
    "section": render_section_slide,
    "content": render_content_slide,
    "table": render_table_slide,
    "closing": render_closing_slide,
}


def build_presentation(summarized_data, output_path, slide_number_offset=1):
    """
    Build a Welspun-branded PPT from summarized slide data.
    Does NOT load the template file — builds from scratch with consistent branding.
    """
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    blank_layout = prs.slide_layouts[6]  # index 6 = blank

    slides_data = summarized_data.get("slides", [])
    slide_counter = slide_number_offset  # counts displayable slides (skip title for numbering)

    for i, slide_data in enumerate(slides_data):
        slide_type = slide_data.get("slide_type", "content")
        renderer = RENDERERS.get(slide_type, render_content_slide)

        ppt_slide = prs.slides.add_slide(blank_layout)
        renderer(ppt_slide, slide_data, slide_counter)

        # Title slides don't get a page number
        if slide_type != "title":
            slide_counter += 1

    # Ensure output directory exists
    out_dir = os.path.dirname(output_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    prs.save(output_path)
    print(f"Saved: {output_path}  ({len(slides_data)} slides)")
    return output_path


def build_from_file(json_path, output_path):
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return build_presentation(data, output_path)


if __name__ == "__main__":
    import sys
    json_in = sys.argv[1] if len(sys.argv) > 1 else "summarized.json"
    out = sys.argv[2] if len(sys.argv) > 2 else "output/output.pptx"
    build_from_file(json_in, out)
