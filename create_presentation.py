#!/usr/bin/env python3
"""
PowerPoint Presentation Generator
Creates a sample presentation with various slide layouts
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_presentation():
    """Create a PowerPoint presentation with multiple slides"""
    
    # Create a presentation object
    prs = Presentation()
    
    # Slide 1: Title Slide
    slide_layout = prs.slide_layouts[0]  # Title slide layout
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = "Welcome to Your Presentation"
    subtitle.text = "Created with Python-PPTX\nA powerful tool for automation"
    
    # Style the title
    title_para = title.text_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)  # Dark blue
    
    # Slide 2: Content Slide with Bullet Points
    slide_layout = prs.slide_layouts[1]  # Title and content layout
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    content = slide.placeholders[1]
    
    title.text = "Key Features & Benefits"
    
    # Add bullet points
    text_frame = content.text_frame
    text_frame.text = "Easy to Use"
    
    # Add more bullet points
    p = text_frame.add_paragraph()
    p.text = "Powerful Automation Capabilities"
    p.level = 0
    
    p = text_frame.add_paragraph()
    p.text = "Professional Looking Results"
    p.level = 0
    
    p = text_frame.add_paragraph()
    p.text = "Customizable Templates"
    p.level = 1
    
    p = text_frame.add_paragraph()
    p.text = "Multiple Layout Options"
    p.level = 1
    
    p = text_frame.add_paragraph()
    p.text = "Cross-Platform Compatibility"
    p.level = 0
    
    # Slide 3: Two Content Layout
    slide_layout = prs.slide_layouts[3]  # Two content layout
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Comparison: Manual vs Automated"
    
    left_content = slide.placeholders[1]
    right_content = slide.placeholders[2]
    
    # Left content
    left_frame = left_content.text_frame
    left_frame.text = "Manual Creation:"
    p = left_frame.add_paragraph()
    p.text = "• Time consuming"
    p = left_frame.add_paragraph()
    p.text = "• Repetitive tasks"
    p = left_frame.add_paragraph()
    p.text = "• Prone to errors"
    p = left_frame.add_paragraph()
    p.text = "• Inconsistent formatting"
    
    # Right content
    right_frame = right_content.text_frame
    right_frame.text = "Automated Creation:"
    p = right_frame.add_paragraph()
    p.text = "• Fast and efficient"
    p = right_frame.add_paragraph()
    p.text = "• Consistent results"
    p = right_frame.add_paragraph()
    p.text = "• Error reduction"
    p = right_frame.add_paragraph()
    p.text = "• Easy to scale"
    
    # Slide 4: Blank slide with custom content
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add a title text box
    left = Inches(1)
    top = Inches(1)
    width = Inches(8)
    height = Inches(1)
    
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.text = "Custom Layout Example"
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.alignment = PP_ALIGN.CENTER
    
    # Add content text box
    left = Inches(1)
    top = Inches(2.5)
    width = Inches(8)
    height = Inches(4)
    
    content_box = slide.shapes.add_textbox(left, top, width, height)
    content_frame = content_box.text_frame
    content_para = content_frame.paragraphs[0]
    content_para.text = "This slide demonstrates how you can create completely custom layouts using Python-PPTX. You have full control over positioning, styling, and content."
    content_para.font.size = Pt(18)
    content_para.alignment = PP_ALIGN.LEFT
    
    # Add another paragraph
    p = content_frame.add_paragraph()
    p.text = "\nYou can add multiple text boxes, images, charts, and other elements to create exactly the presentation you need."
    p.font.size = Pt(16)
    p.font.color.rgb = RGBColor(102, 102, 102)  # Gray
    
    # Slide 5: Final slide
    slide_layout = prs.slide_layouts[1]  # Title and content layout
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    content = slide.placeholders[1]
    
    title.text = "Next Steps"
    
    text_frame = content.text_frame
    text_frame.text = "Customize this presentation for your needs"
    
    p = text_frame.add_paragraph()
    p.text = "Add your own content and branding"
    
    p = text_frame.add_paragraph()
    p.text = "Explore advanced features like charts and images"
    
    p = text_frame.add_paragraph()
    p.text = "Automate your presentation workflow"
    
    p = text_frame.add_paragraph()
    p.text = "Share with your team and stakeholders"
    
    # Save the presentation
    filename = "/workspace/sample_presentation.pptx"
    prs.save(filename)
    print(f"✅ Presentation created successfully: {filename}")
    print(f"📊 Total slides: {len(prs.slides)}")
    
    return filename

if __name__ == "__main__":
    create_presentation()