import google.generativeai as genai
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
import json
import re

from pptx.enum.text import PP_ALIGN

def generate_slide_content(title, description, api_key):
    """
    Generates slide content using Gemini API.
    Returns a list of dictionaries, each representing a slide.
    """
    if not api_key:
        raise ValueError("API Key is required.")

    genai.configure(api_key=api_key)
    
    # Try using gemini-1.5-flash, fall back to gemini-pro if not found
    model_name = 'gemini-2.5-flash'
    try:
        model = genai.GenerativeModel(model_name)
    except:
        model_name = 'gemini-pro'
        model = genai.GenerativeModel('gemini-pro')

    prompt = f"""
    Create a PowerPoint presentation outline for the following topic:
    Title: {title}
    Description: {description}

    The output should be a JSON object with one key: "slides".
    
    "slides": An array where each object represents a slide and has the following keys:
    - "layout": One of ["Title Slide", "Title and Content"].
    - "title": The title of the slide.
    - "content": The content of the slide.
        - For "Title Slide": A single string (subtitle).
        - For "Title and Content": A LIST of strings (bullet points).
    - "background_color": Hex code for this specific slide's background.
    - "title_color": Hex code for this specific slide's title text.
    - "content_color": Hex code for this specific slide's body text.

    CRITICAL INSTRUCTIONS:
    1. Generate exactly 5 slides.
    2. **EACH SLIDE MUST HAVE A DIFFERENT BACKGROUND COLOR.** Do not repeat background colors.
    3. Ensure HIGH CONTRAST between text and background.
    4. Slide 1 must be a "Title Slide".
    5. ALL other slides (2-5) MUST be "Title and Content".
    6. **DO NOT include placeholders like "[Your Name]" or "[Organization]".** Just the title and subtitle.
    7. **DO NOT use Markdown formatting** (like **bold**, *italics*) in the content. Provide plain text only.
    8. **DO NOT include bullet points or hyphens** at the start of content strings. The presentation software adds bullets automatically.
    9. For "Title and Content" slides, ensure "content" is a list of at least 6-7 distinct points.
    
    Ensure the JSON is valid.
    """

    try:
        response = model.generate_content(prompt)
        # Extract JSON from the response (handle potential markdown code blocks)
        text = response.text
        match = re.search(r'```json\s*(.*?)\s*```', text, re.DOTALL)
        if match:
            json_str = match.group(1)
        else:
            json_str = text
        
        data = json.loads(json_str)
        return data
    except Exception as e:
        raise Exception(f"Failed to generate content: {e}")

def hex_to_rgb(hex_color):
    """Converts hex color string to RGB tuple."""
    hex_color = hex_color.lstrip('#')
    return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))

def apply_slide_style(slide, slide_info):
    """Applies background and text colors to a slide based on its specific info."""
    # Parse colors with defaults
    bg_color = slide_info.get("background_color", "#FFFFFF")
    title_color = slide_info.get("title_color", "#000000")
    content_color = slide_info.get("content_color", "#000000")

    bg_rgb = hex_to_rgb(bg_color)
    title_rgb = hex_to_rgb(title_color)
    content_rgb = hex_to_rgb(content_color)

    # Set Background Color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*bg_rgb)

    # Iterate through shapes to set text color
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        
        text_frame = shape.text_frame
        for paragraph in text_frame.paragraphs:
            for run in paragraph.runs:
                if shape == slide.shapes.title:
                    run.font.color.rgb = RGBColor(*title_rgb)
                else:
                    run.font.color.rgb = RGBColor(*content_rgb)

def create_presentation(data):
    """
    Creates a PowerPoint file from the slide data.
    Returns the filename of the saved presentation.
    """
    prs = Presentation()
    
    slides_data = data.get("slides", [])

    for slide_info in slides_data:
        layout_name = slide_info.get("layout", "Title and Content")
        
        # Map layout names to indices
        if layout_name == "Title Slide":
            slide_layout = prs.slide_layouts[0]
        elif layout_name == "Section Header":
            slide_layout = prs.slide_layouts[2]
        else:
            slide_layout = prs.slide_layouts[1] # Title and Content

        slide = prs.slides.add_slide(slide_layout)

        # Set title
        if slide.shapes.title:
            title_shape = slide.shapes.title
            title_shape.text = slide_info.get("title", "Untitled")
            
            # Standardize Title Formatting
            for paragraph in title_shape.text_frame.paragraphs:
                paragraph.font.bold = True
                
                if layout_name == "Title Slide":
                    paragraph.font.size = Pt(44)
                    paragraph.alignment = PP_ALIGN.LEFT # Left alignment
                    # Move title up a bit to make room and set width/margin
                    title_shape.left = Inches(1)
                    title_shape.top = Inches(2.5)
                    title_shape.width = Inches(8)
                    title_shape.height = Inches(1.5)
                elif layout_name == "Section Header":
                    paragraph.font.size = Pt(44)
                    paragraph.alignment = PP_ALIGN.CENTER # Center
                else:
                    paragraph.font.size = Pt(36)
                    paragraph.alignment = PP_ALIGN.LEFT # Changed to Left for consistency

        # Set content
        content_data = slide_info.get("content", "")
        
        # Handle different layouts
        if layout_name == "Title Slide":
            # Subtitle is usually the second placeholder
            if len(slide.placeholders) > 1:
                subtitle = content_data
                if isinstance(subtitle, list):
                    subtitle = "\n".join(subtitle)
                
                subtitle_shape = slide.placeholders[1]
                p = subtitle_shape.text_frame.paragraphs[0]
                p.text = subtitle
                p.font.size = Pt(24)
                p.alignment = PP_ALIGN.LEFT # Left alignment
                
                # Move subtitle up, closer to title, and align
                subtitle_shape.left = Inches(1) # Same left margin as title
                subtitle_shape.top = Inches(4) # Just below title
                subtitle_shape.width = Inches(8) # Same width as title
                subtitle_shape.height = Inches(1)
        
        elif layout_name == "Section Header":
            # Text is usually the second placeholder
            if len(slide.placeholders) > 1:
                desc = content_data
                if isinstance(desc, list):
                    desc = "\n".join(desc)
                
                p = slide.placeholders[1].text_frame.paragraphs[0]
                p.text = desc
                p.font.size = Pt(24)
                p.alignment = PP_ALIGN.CENTER # Center alignment

        elif layout_name == "Title and Content":
            # Content placeholder
            if len(slide.placeholders) > 1:
                content_placeholder = slide.placeholders[1]
                text_frame = content_placeholder.text_frame
                text_frame.clear()

                points = content_data if isinstance(content_data, list) else [content_data]
                for point in points:
                    p = text_frame.add_paragraph()
                    p.text = point
                    p.font.size = Pt(20) # Slightly larger for readability
                    # Bullet points usually left aligned by default

        # Apply Slide Style
        apply_slide_style(slide, slide_info)

    filename = "generated_presentation.pptx"
    prs.save(filename)
    return filename
