import io
import base64
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PyPDF2 import PdfReader

def extract_pptx_content(file_bytes: bytes):
    """
    Parses PPTX file in memory, extracting titles, body text, tables,
    notes, and embedded image binary streams.
    """
    prs = Presentation(io.BytesIO(file_bytes))
    slides_data = []

    for index, slide in enumerate(prs.slides):
        slide_info = {
            "slide_number": index + 1,
            "title": "",
            "elements": [],
            "notes": "",
            "images": []
        }
        
        # Extract Speaker Notes
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            slide_info["notes"] = slide.notes_slide.notes_text_frame.text.strip()
            
        # Parse Shapes on the Slide
        image_counter = 0
        for shape in slide.shapes:
            # 1. Text Frames & Titles
            if shape.has_text_frame:
                text = shape.text.strip()
                if not text:
                    continue
                
                # Check if it is a slide title shape
                is_title = (
                    shape == slide.shapes.title 
                    or "title" in shape.name.lower()
                )
                
                if is_title:
                    slide_info["title"] = text
                else:
                    paragraphs = []
                    for paragraph in shape.text_frame.paragraphs:
                        paragraphs.append({
                            "text": paragraph.text.strip(),
                            "level": paragraph.level
                        })
                    slide_info["elements"].append({
                        "type": "text",
                        "paragraphs": paragraphs
                    })
            
            # 2. Extract Tables
            elif shape.has_table:
                table_data = []
                for row in shape.table.rows:
                    row_data = [cell.text.strip() for cell in row.cells]
                    table_data.append(row_data)
                slide_info["elements"].append({
                    "type": "table",
                    "data": table_data
                })

            # 3. Extract Embedded Images
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                image = shape.image
                image_bytes = image.blob
                image_ext = image.ext
                image_name = f"slide_{index+1}_img_{image_counter}.{image_ext}"
                
                # For inline display, encode image as base64 to preview on client
                base64_data = base64.b64encode(image_bytes).decode("utf-8")
                
                slide_info["images"].append({
                    "name": image_name,
                    "content_type": f"image/{image_ext}",
                    "base64_data": base64_data
                })
                image_counter += 1

        # Fallback title if none is found
        if not slide_info["title"]:
            slide_info["title"] = f"Slide {index + 1}"
            
        slides_data.append(slide_info)

    return slides_data


def extract_pdf_content(file_bytes: bytes):
    """
    Parses PDF file in memory, treating each page as a slide.
    Extracts text, structures headings, and grabs embedded images.
    """
    reader = PdfReader(io.BytesIO(file_bytes))
    slides_data = []

    for index, page in enumerate(reader.pages):
        slide_info = {
            "slide_number": index + 1,
            "title": "",
            "elements": [],
            "notes": "",
            "images": []
        }

        # Extract Text
        text = page.extract_text()
        if text:
            lines = [line.strip() for line in text.split("\n") if line.strip()]
            if lines:
                # Treat the first non-empty line as the Slide Title
                slide_info["title"] = lines[0]
                
                # Treat the remaining lines as body text elements
                paragraphs = [{"text": line, "level": 0} for line in lines[1:]]
                if paragraphs:
                    slide_info["elements"].append({
                        "type": "text",
                        "paragraphs": paragraphs
                    })
        
        # Fallback Title if no text is parsed
        if not slide_info["title"]:
            slide_info["title"] = f"Page {index + 1}"

        # Extract Embedded Images from PDF page
        image_counter = 0
        try:
            images_list = getattr(page, "images", [])
            for img_file in images_list:
                try:
                    image_bytes = img_file.data
                    image_name = f"page_{index+1}_img_{image_counter}.png"
                    
                    base64_data = base64.b64encode(image_bytes).decode("utf-8")
                    slide_info["images"].append({
                        "name": image_name,
                        "content_type": "image/png",
                        "base64_data": base64_data
                    })
                    image_counter += 1
                except Exception:
                    # Skip any malformed or unextractable image stream
                    continue
        except Exception:
            # Skip image extraction for this page if PyPDF2 getter crashes
            pass

        slides_data.append(slide_info)

    return slides_data
