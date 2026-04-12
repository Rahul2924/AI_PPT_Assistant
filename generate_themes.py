from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE

def create_default_theme(filename="themes/default.pptx"):
    prs = Presentation()
    # Title Slide (layout 0)
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = "Default Theme Title"
    subtitle.text = "Default Theme Subtitle"

    # Title and Content Slide (layout 1)
    bullet_slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(bullet_slide_layout)
    title = slide.shapes.title
    body = slide.placeholders[1]
    title.text = "Default Theme Content Slide"
    tf = body.text_frame
    p = tf.add_paragraph()
    p.text = "Bullet point 1"
    p = tf.add_paragraph()
    p.text = "Bullet point 2"
    prs.save(filename)

def create_modern_theme(filename="themes/modern.pptx"):
    prs = Presentation()
    # Set a background color for all slides (example of a simple theme change)
    # This is a more advanced customization, for simplicity, we'll just change text colors/fonts

    # Title Slide (layout 0)
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = "Modern Theme Title"
    subtitle.text = "Modern Theme Subtitle"

    # Change font and color for title
    title.text_frame.paragraphs[0].font.name = 'Arial'
    title.text_frame.paragraphs[0].font.size = Pt(48)
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0x00, 0x70, 0xC0) # Blue

    # Change font and color for subtitle
    subtitle.text_frame.paragraphs[0].font.name = 'Arial'
    subtitle.text_frame.paragraphs[0].font.size = Pt(24)
    subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(0x00, 0xB0, 0xF0) # Lighter Blue

    # Title and Content Slide (layout 1)
    bullet_slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(bullet_slide_layout)
    title = slide.shapes.title
    body = slide.placeholders[1]
    title.text = "Modern Theme Content Slide"
    tf = body.text_frame
    p = tf.add_paragraph()
    p.text = "Bullet point 1"
    p.font.name = 'Arial'
    p.font.size = Pt(18)
    p.font.color.rgb = RGBColor(0x33, 0x33, 0x33) # Dark Gray
    p = tf.add_paragraph()
    p.text = "Bullet point 2"
    p.font.name = 'Arial'
    p.font.size = Pt(18)
    p.font.color.rgb = RGBColor(0x33, 0x33, 0x33) # Dark Gray

    prs.save(filename)

def create_elegant_theme(filename="themes/elegant.pptx"):
    prs = Presentation()
    # Title Slide (layout 0)
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = "Elegant Theme Title"
    subtitle.text = "Elegant Theme Subtitle"

    # Change font and color for title
    title.text_frame.paragraphs[0].font.name = 'Georgia'
    title.text_frame.paragraphs[0].font.size = Pt(54)
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0x5B, 0x5B, 0x5B) # Dark Gray

    # Change font and color for subtitle
    subtitle.text_frame.paragraphs[0].font.name = 'Georgia'
    subtitle.text_frame.paragraphs[0].font.size = Pt(28)
    subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(0x80, 0x80, 0x80) # Medium Gray

    # Title and Content Slide (layout 1)
    bullet_slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(bullet_slide_layout)
    title = slide.shapes.title
    body = slide.placeholders[1]
    title.text = "Elegant Theme Content Slide"
    tf = body.text_frame
    p = tf.add_paragraph()
    p.text = "Bullet point 1"
    p.font.name = 'Georgia'
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(0x40, 0x40, 0x40) # Darker Gray
    p = tf.add_paragraph()
    p.text = "Bullet point 2"
    p.font.name = 'Georgia'
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(0x40, 0x40, 0x40) # Darker Gray

    prs.save(filename)

if __name__ == "__main__":
    import os
    if not os.path.exists("themes"):
        os.makedirs("themes")
    create_default_theme()
    create_modern_theme()
    create_elegant_theme()
    print("Sample themes created in the 'themes' directory.")