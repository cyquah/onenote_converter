import io
import base64
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PyPDF2 import PdfReader
from PyPDF2.filters import _xobj_to_image
import pdfplumber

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


def extract_images_manually(pypdf_page, page_index):
    """
    Safely extracts images directly from PDF Resources to bypass PyPDF2's page.images crashes.
    """
    extracted = []
    try:
        resources = pypdf_page.get("/Resources", {})
        if hasattr(resources, "get_object"):
            resources = resources.get_object()
            
        xobjects = resources.get("/XObject", {})
        if hasattr(xobjects, "get_object"):
            xobjects = xobjects.get_object()
            
        image_counter = 0
        for name in xobjects:
            xobject = xobjects[name]
            if hasattr(xobject, "get_object"):
                xobject = xobject.get_object()
                
            # Check if this object is an image subtype
            if xobject.get("/Subtype") == "/Image":
                try:
                    extension, byte_stream = _xobj_to_image(xobject)
                    if extension is not None:
                        image_ext = extension[1:] if extension.startswith('.') else extension
                        extracted.append({
                            "name": f"page_{page_index}_img_{image_counter}.{image_ext}",
                            "content_type": f"image/{image_ext}",
                            "bytes": byte_stream
                        })
                        image_counter += 1
                except Exception:
                    # Ignore and continue if a single image fails to decode (e.g. background PA mode)
                    continue
    except Exception:
        pass
    return extracted


def extract_pdf_content(file_bytes: bytes):
    """
    Parses PDF file using pdfplumber to maintain structure and chronological alignment.
    Filters out background images based on page dimension ratios.
    """
    pypdf_reader = PdfReader(io.BytesIO(file_bytes))
    slides_data = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for index, pdf_page in enumerate(pdf.pages):
            page_width = pdf_page.width
            page_height = pdf_page.height
            
            slide_info = {
                "slide_number": index + 1,
                "title": f"Page {index + 1}", # Default Title
                "elements": [],
                "notes": "",
                "images": []
            }

            # List to collect both text lines and inline images to sort chronologically by 'top' coordinate
            layout_elements = []

            # 1. Extract Words and group them into lines by top coordinate
            words = pdf_page.extract_words()
            lines = {}
            for w in words:
                found = False
                for top_coord in lines:
                    # Group words within 5 units of vertical space as the same line
                    if abs(w['top'] - top_coord) < 5:
                        lines[top_coord].append(w)
                        found = True
                        break
                if not found:
                    lines[w['top']] = [w]

            for top_coord, line_words in lines.items():
                line_words.sort(key=lambda x: x['x0'])
                line_text = " ".join([w['text'] for w in line_words]).strip()
                if line_text:
                    x0 = min([w['x0'] for w in line_words])
                    x1 = max([w['x1'] for w in line_words])
                    layout_elements.append({
                        "type": "text",
                        "top": top_coord,
                        "x0": x0,
                        "x1": x1,
                        "text": line_text
                    })

            # 2. Extract slide images manually & safely
            pypdf_page = pypdf_reader.pages[index]
            safe_images = extract_images_manually(pypdf_page, index + 1)

            # 3. Extract non-background images from pdfplumber
            for img_idx, img in enumerate(pdf_page.images):
                # Filter out background images (usually covering > 85% of slide width and height)
                is_background = (img['width'] > 0.85 * page_width) and (img['height'] > 0.85 * page_height)
                if is_background:
                    continue

                # Retrieve matching binary image data from our safe manually extracted images
                base64_data = None
                content_type = "image/png"
                
                # Aligning pdfplumber images with our safe images list
                if img_idx < len(safe_images):
                    try:
                        matched_img = safe_images[img_idx]
                        base64_data = base64.b64encode(matched_img["bytes"]).decode("utf-8")
                        content_type = matched_img["content_type"]
                    except Exception:
                        pass

                if base64_data:
                    image_name = f"page_{index+1}_img_{img_idx}.png"
                    layout_elements.append({
                        "type": "image",
                        "top": img['top'],
                        "name": image_name,
                        "content_type": content_type,
                        "base64_data": base64_data
                    })

            # 4. Sort all elements (text lines and images) chronologically from top to bottom
            layout_elements.sort(key=lambda x: x['top'])

            # Reconstruct columns by checking horizontal midpoints
            mid_x = page_width / 2
            sorted_elements = []
            temp_left = []
            temp_right = []

            for el in layout_elements:
                if el["type"] == "text":
                    is_left = el["x1"] < (mid_x + 30)
                    is_right = el["x0"] > (mid_x - 30)

                    if is_left and not is_right:
                        temp_left.append(el)
                    elif is_right and not is_left:
                        temp_right.append(el)
                    else:
                        # Full-width line: flush accumulated left and right columns first
                        if temp_left or temp_right:
                            sorted_elements.extend(temp_left)
                            sorted_elements.extend(temp_right)
                            temp_left = []
                            temp_right = []
                        sorted_elements.append(el)
                else:
                    # Image or other element: flush columns
                    if temp_left or temp_right:
                        sorted_elements.extend(temp_left)
                        sorted_elements.extend(temp_right)
                        temp_left = []
                        temp_right = []
                    sorted_elements.append(el)

            # Final flush of columns at the end of the page
            if temp_left or temp_right:
                sorted_elements.extend(temp_left)
                sorted_elements.extend(temp_right)

            # 5. Format layout elements for the previewer & exporter
            paragraphs = []
            for element in sorted_elements:
                if element["type"] == "text":
                    paragraphs.append({
                        "text": element["text"],
                        "level": 0
                    })
                elif element["type"] == "image":
                    # Add any text accumulated so far as a text element
                    if paragraphs:
                        slide_info["elements"].append({
                            "type": "text",
                            "paragraphs": paragraphs
                        })
                        paragraphs = []
                    
                    # Store image in elements to preserve inline order
                    slide_info["elements"].append({
                        "type": "image",
                        "name": element["name"]
                    })
                    
                    # Store image in the slide images list for multipart binary export
                    slide_info["images"].append({
                        "name": element["name"],
                        "content_type": element["content_type"],
                        "base64_data": element["base64_data"]
                    })
            
            if paragraphs:
                slide_info["elements"].append({
                    "type": "text",
                    "paragraphs": paragraphs
                })

            # Use the first text element as the title if available
            text_lines = [el["text"] for el in sorted_elements if el["type"] == "text"]
            if text_lines:
                slide_info["title"] = text_lines[0]

            slides_data.append(slide_info)

    return slides_data
