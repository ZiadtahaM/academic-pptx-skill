"""
Styling definitions for the presentation.
"""
from pptx.dml.color import RGBColor
from pptx.util import Inches

# Slide Dimensions
SLIDE_WIDTH_INCHES = 13.333
SLIDE_HEIGHT_INCHES = 7.5

# Color Palette
COLORS = {
    "bg": RGBColor(15, 23, 42),          # #0F172A
    "card_bg": RGBColor(30, 41, 59),     # #1E293B
    "text_primary": RGBColor(248, 250, 252), # #F8FAFC
    "text_muted": RGBColor(148, 163, 184),   # #94A3B8
    "accent_purple": RGBColor(124, 58, 237), # #7C3AED
    "accent_cyan": RGBColor(6, 182, 212),    # #06B6D4
    "accent_pink": RGBColor(236, 72, 153),   # #EC4899
}

def apply_background(slide, prs):
    """Applies the default background color to a slide."""
    from pptx.enum.shapes import MSO_SHAPE
    
    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLORS["bg"]
    bg.line.color.rgb = COLORS["bg"]
    return bg
