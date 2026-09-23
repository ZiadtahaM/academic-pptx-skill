"""
Core logic for generating academic presentations.
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

from styles import SLIDE_WIDTH_INCHES, SLIDE_HEIGHT_INCHES, COLORS, apply_background

def build_title_slide(prs):
    """Builds the hero-centric title slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6]) # Blank layout
    apply_background(slide, prs)

    tx_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.2), Inches(10.3), Inches(3.0))
    tf = tx_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "Autonomous AI Agent Ecosystem"
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = COLORS["text_primary"]
    p.alignment = PP_ALIGN.CENTER

    p2 = tf.add_paragraph()
    p2.text = "Multi-Model Consensus, Zero-Latency Fallbacks & Distributed Execution"
    p2.font.size = Pt(22)
    p2.font.color.rgb = COLORS["accent_cyan"]
    p2.alignment = PP_ALIGN.CENTER

def build_architecture_slide(prs):
    """Builds the architecture matrix slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    apply_background(slide, prs)

    head_box = slide.shapes.add_textbox(Inches(1.0), Inches(0.8), Inches(11.3), Inches(1.0))
    htf = head_box.text_frame
    hp = htf.paragraphs[0]
    hp.text = "Core Autonomous Subsystems"
    hp.font.size = Pt(32)
    hp.font.bold = True
    hp.font.color.rgb = COLORS["text_primary"]

    cards_data = [
        ("01. OmniRoute Gateway", "Routes across 343+ LLMs with instant priority fallback & 58% token compression.", COLORS["accent_purple"]),
        ("02. Scrapling Engine", "Stealth HTTP crawler bypassing Cloudflare with automated TLS fingerprint rotation.", COLORS["accent_cyan"]),
        ("03. Hyperframes & MAGI-2", "Declarative scene compiler rendering 60 FPS video assets with Flash MoE inference.", COLORS["accent_pink"])
    ]

    for i, (title, desc, color) in enumerate(cards_data):
        left = Inches(1.0 + i * 3.9)
        top = Inches(2.2)
        width = Inches(3.5)
        height = Inches(4.2)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = COLORS["card_bg"]
        card.line.color.rgb = color
        card.line.width = Pt(1.5)

        ctf = card.text_frame
        ctf.word_wrap = True
        
        cp1 = ctf.paragraphs[0]
        cp1.text = "\n" + title
        cp1.font.size = Pt(20)
        cp1.font.bold = True
        cp1.font.color.rgb = color
        
        cp2 = ctf.add_paragraph()
        cp2.text = "\n" + desc
        cp2.font.size = Pt(14)
        cp2.font.color.rgb = COLORS["text_muted"]

def build_metrics_slide(prs):
    """Builds the telemetry and results slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    apply_background(slide, prs)

    t_box = slide.shapes.add_textbox(Inches(1.0), Inches(0.8), Inches(11.3), Inches(1.0))
    ttf = t_box.text_frame
    tp = ttf.paragraphs[0]
    tp.text = "Production Performance Verification"
    tp.font.size = Pt(32)
    tp.font.bold = True
    tp.font.color.rgb = COLORS["text_primary"]

    metrics = [
        ("28 ms", "P99 Routing Latency"),
        ("12,379", "OmniRoute Source Files"),
        ("20 Rules", "AI Agent Mistakes Guarded"),
        ("100%", "Offline Local Execution")
    ]

    for i, (val, label) in enumerate(metrics):
        left = Inches(1.0 + i * 2.9)
        top = Inches(2.5)
        width = Inches(2.6)
        height = Inches(2.6)

        mcard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        mcard.fill.solid()
        mcard.fill.fore_color.rgb = COLORS["card_bg"]
        mcard.line.color.rgb = COLORS["accent_purple"]
        mcard.line.width = Pt(1)

        mtf = mcard.text_frame
        mtf.word_wrap = True

        mp1 = mtf.paragraphs[0]
        mp1.text = "\n" + val
        mp1.font.size = Pt(28)
        mp1.font.bold = True
        mp1.font.color.rgb = COLORS["accent_cyan"]
        mp1.alignment = PP_ALIGN.CENTER

        mp2 = mtf.add_paragraph()
        mp2.text = "\n" + label
        mp2.font.size = Pt(13)
        mp2.font.color.rgb = COLORS["text_primary"]
        mp2.alignment = PP_ALIGN.CENTER

def create_academic_presentation(output_path: str):
    """Main generator function for the presentation."""
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_INCHES)
    prs.slide_height = Inches(SLIDE_HEIGHT_INCHES)

    build_title_slide(prs)
    build_architecture_slide(prs)
    build_metrics_slide(prs)

    prs.save(output_path)
