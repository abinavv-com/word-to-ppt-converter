"""
create_template.py
Creates a Welspun-style PowerPoint template with branded slide layouts.
Color scheme: Navy #003366, Gold #C9A84C, White text
Run: python create_template.py
Output: welspun_template.pptx

LAYOUT INDEX MAP (used by builder.py):
  0 — Title Slide (large title + subtitle)
  1 — Section Header (section divider with section name)
  2 — Content / Bullets (title + body text area)
  3 — Table Slide (title + table placeholder)
  4 — Closing Slide (thank you / end frame)
"""

import shutil
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


# Welspun brand colours
NAVY = RGBColor(0x00, 0x33, 0x66)
GOLD = RGBColor(0xC9, 0xA8, 0x4C)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)
DARK_GREY = RGBColor(0x33, 0x33, 0x33)

# Slide dimensions: widescreen 16:9
SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


def _fill_solid(shape, color):
    """Fill a shape with a solid colour."""
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = color


def _set_font(run, size_pt, bold=False, color=None):
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color


def _add_textbox(slide, left, top, width, height, text, font_size, bold=False,
                 font_color=WHITE, align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    _set_font(run, font_size, bold=bold, color=font_color)
    return txBox


def _add_rect(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE = 1
        left, top, width, height
    )
    _fill_solid(shape, color)
    shape.line.fill.background()  # no border
    return shape


def build_title_slide(slide):
    """Layout 0: Title slide — full navy background, gold bar, company name."""
    # Background
    bg = _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)

    # Gold accent bar (horizontal) near bottom third
    _add_rect(slide, 0, Inches(4.8), SLIDE_W, Inches(0.06), GOLD)

    # Company name top-left
    _add_textbox(slide, Inches(0.6), Inches(0.4), Inches(5), Inches(0.5),
                 "WELSPUN CORP LTD  |  PIPE DIVISION",
                 font_size=11, bold=False, font_color=GOLD)

    # Main title placeholder
    _add_textbox(slide, Inches(0.6), Inches(1.8), Inches(11.5), Inches(1.8),
                 "Presentation Title",
                 font_size=36, bold=True, font_color=WHITE, align=PP_ALIGN.LEFT)

    # Subtitle placeholder
    _add_textbox(slide, Inches(0.6), Inches(3.8), Inches(9), Inches(0.9),
                 "Subtitle / Period / Prepared by",
                 font_size=18, bold=False, font_color=GOLD)

    # Date placeholder bottom right
    _add_textbox(slide, Inches(10.5), Inches(6.8), Inches(2.5), Inches(0.4),
                 "June 2026",
                 font_size=10, bold=False, font_color=LIGHT_GREY, align=PP_ALIGN.RIGHT)


def build_section_header_slide(slide):
    """Layout 1: Section header — navy left band + white right area."""
    # Full white background
    bg = _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, WHITE)

    # Navy left band
    _add_rect(slide, 0, 0, Inches(4.2), SLIDE_H, NAVY)

    # Gold accent bar — vertical on right edge of navy band
    _add_rect(slide, Inches(4.15), 0, Inches(0.06), SLIDE_H, GOLD)

    # Section number / label on navy side
    _add_textbox(slide, Inches(0.4), Inches(2.5), Inches(3.4), Inches(0.6),
                 "SECTION",
                 font_size=11, bold=False, font_color=GOLD, align=PP_ALIGN.LEFT)

    _add_textbox(slide, Inches(0.4), Inches(3.1), Inches(3.4), Inches(1.5),
                 "Section Title",
                 font_size=28, bold=True, font_color=WHITE, align=PP_ALIGN.LEFT)

    # Subtitle on right side
    _add_textbox(slide, Inches(4.6), Inches(3.0), Inches(8.2), Inches(1.2),
                 "Section subtitle or brief description",
                 font_size=20, bold=False, font_color=DARK_GREY, align=PP_ALIGN.LEFT)

    # Company wordmark bottom-left
    _add_textbox(slide, Inches(0.4), Inches(6.8), Inches(3), Inches(0.4),
                 "WELSPUN CORP LTD",
                 font_size=9, bold=False, font_color=GOLD)


def build_content_slide(slide):
    """Layout 2: Content / Bullets — navy header bar, white body."""
    # White background
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, WHITE)

    # Navy header band
    _add_rect(slide, 0, 0, SLIDE_W, Inches(1.2), NAVY)

    # Gold underline on header
    _add_rect(slide, 0, Inches(1.2), SLIDE_W, Inches(0.05), GOLD)

    # Slide title in header
    _add_textbox(slide, Inches(0.5), Inches(0.15), Inches(11.5), Inches(0.9),
                 "Slide Title",
                 font_size=24, bold=True, font_color=WHITE, align=PP_ALIGN.LEFT)

    # Body text area (bullets will be added dynamically by builder.py)
    _add_textbox(slide, Inches(0.5), Inches(1.5), Inches(12.3), Inches(5.5),
                 "• Bullet point 1\n• Bullet point 2\n• Bullet point 3",
                 font_size=16, bold=False, font_color=DARK_GREY, align=PP_ALIGN.LEFT)

    # Slide number placeholder
    _add_textbox(slide, Inches(12.0), Inches(7.1), Inches(1.1), Inches(0.3),
                 "##",
                 font_size=9, bold=False, font_color=GOLD, align=PP_ALIGN.RIGHT)

    # Footer line
    _add_rect(slide, 0, Inches(7.1), SLIDE_W, Inches(0.04), GOLD)


def build_table_slide(slide):
    """Layout 3: Table slide — same header as content slide, space for table."""
    # White background
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, WHITE)

    # Navy header band
    _add_rect(slide, 0, 0, SLIDE_W, Inches(1.2), NAVY)

    # Gold underline
    _add_rect(slide, 0, Inches(1.2), SLIDE_W, Inches(0.05), GOLD)

    # Slide title
    _add_textbox(slide, Inches(0.5), Inches(0.15), Inches(11.5), Inches(0.9),
                 "Table Title",
                 font_size=24, bold=True, font_color=WHITE, align=PP_ALIGN.LEFT)

    # Placeholder label for table area
    _add_textbox(slide, Inches(0.5), Inches(1.5), Inches(6), Inches(0.4),
                 "[Table will be inserted here]",
                 font_size=12, bold=False, font_color=GOLD, align=PP_ALIGN.LEFT)

    # Footer
    _add_rect(slide, 0, Inches(7.1), SLIDE_W, Inches(0.04), GOLD)
    _add_textbox(slide, Inches(12.0), Inches(7.1), Inches(1.1), Inches(0.3),
                 "##",
                 font_size=9, bold=False, font_color=GOLD, align=PP_ALIGN.RIGHT)


def build_closing_slide(slide):
    """Layout 4: Closing slide — navy with gold thank you text."""
    # Navy background
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)

    # Gold horizontal bar (top)
    _add_rect(slide, 0, Inches(2.5), SLIDE_W, Inches(0.06), GOLD)

    # Gold horizontal bar (bottom)
    _add_rect(slide, 0, Inches(5.0), SLIDE_W, Inches(0.06), GOLD)

    # Thank you text
    _add_textbox(slide, 0, Inches(2.9), SLIDE_W, Inches(1.5),
                 "Thank You",
                 font_size=48, bold=True, font_color=WHITE, align=PP_ALIGN.CENTER)

    # Subtitle
    _add_textbox(slide, Inches(2), Inches(4.5), Inches(9.33), Inches(0.8),
                 "Welspun Corp Ltd  |  Pipe Division  |  Operations Excellence",
                 font_size=14, bold=False, font_color=GOLD, align=PP_ALIGN.CENTER)

    # Contact placeholder
    _add_textbox(slide, Inches(3), Inches(6.3), Inches(7), Inches(0.5),
                 "For queries: operations@welspun.com",
                 font_size=11, bold=False, font_color=LIGHT_GREY, align=PP_ALIGN.CENTER)


def create_template(output_path="welspun_template.pptx"):
    """
    If Initiative 003 template exists, copy it.
    Otherwise build a fresh Welspun-style template.
    """
    src_003 = r"D:\HMC work\003-financial-ppt-generator\welspun_template.pptx"
    if os.path.exists(src_003):
        shutil.copy2(src_003, output_path)
        print(f"Copied existing template from 003: {output_path}")
        return output_path

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # Use blank layout for all slides (we draw everything manually)
    blank_layout = prs.slide_layouts[6]  # index 6 is blank in default pptx

    # Build one slide per layout type
    slide_builders = [
        build_title_slide,      # layout index 0
        build_section_header_slide,  # layout index 1
        build_content_slide,    # layout index 2
        build_table_slide,      # layout index 3
        build_closing_slide,    # layout index 4
    ]

    for builder_fn in slide_builders:
        slide = prs.slides.add_slide(blank_layout)
        builder_fn(slide)

    prs.save(output_path)
    print(f"Welspun template saved: {output_path}")
    print("Layout index map:")
    print("  0 = Title Slide")
    print("  1 = Section Header")
    print("  2 = Content / Bullets")
    print("  3 = Table Slide")
    print("  4 = Closing Slide")
    return output_path


if __name__ == "__main__":
    create_template()
