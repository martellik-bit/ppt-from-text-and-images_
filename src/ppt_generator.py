# src/ppt_generator.py

import os
from typing import List, Optional, Dict, Any
from pptx import Presentation
from pptx.util import Inches

def build_presentation_from_text_and_images(
    image_paths: List[str],
    outline: Dict[str, Any],
    output_path: str,
    template_path: Optional[str] = None,
    include_images: bool = True,
) -> str:
    """
    Build a PPTX file from a list of images and a text outline.

    outline example:
    {
      "title": "My Deck",
      "subtitle": "Created with Claude + python-pptx",
      "slides": [
        {"title": "Slide 1", "body": "Line 1\nLine 2"},
        {"title": "Slide 2", "body": "Another slide"}
      ]
    }
    """
    if template_path and os.path.exists(template_path):
        prs = Presentation(template_path)
    else:
        prs = Presentation()

    # Title slide
    title_slide_layout = prs.slide_layouts[0]  # usually title slide
    title_slide = prs.slides.add_slide(title_slide_layout)

    title = outline.get("title", "Presentation")
    subtitle = outline.get("subtitle", "")

    title_placeholder = title_slide.shapes.title
    subtitle_placeholder = title_slide.placeholders[1] if len(title_slide.placeholders) > 1 else None

    title_placeholder.text = title
    if subtitle_placeholder:
        subtitle_placeholder.text = subtitle

    # Content slides
    slide_meta = outline.get("slides", [])
    for idx, slide_data in enumerate(slide_meta):
        slide_layout = prs.slide_layouts[6]  # usually blank layout
        slide = prs.slides.add_slide(slide_layout)

        slide_title = slide_data.get("title")
        slide_body = slide_data.get("body")

        # Title (if any)
        if slide_title:
            tx_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(1))
            tf = tx_box.text_frame
            tf.text = slide_title

        # Image (only if include_images is True and image exists)
        if include_images and idx < len(image_paths):
            image_path = image_paths[idx]
            if os.path.exists(image_path):
                left = Inches(1)
                top = Inches(1.5)
                width = Inches(8)
                slide.shapes.add_picture(image_path, left, top, width=width)

        # Body text - adjust position based on whether images are included
        if slide_body:
            if include_images:
                # Position below image
                tx_box = slide.shapes.add_textbox(Inches(1), Inches(5.3), Inches(8), Inches(1.5))
            else:
                # Position in center area for text-only slides
                tx_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5))
            tf = tx_box.text_frame
            tf.text = slide_body

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    return output_path
