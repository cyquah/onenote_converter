import logging
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from typing import List
import json

import sys
import os
current_dir = os.path.dirname(os.path.abspath(__file__))
parent_dir = os.path.dirname(current_dir)
if current_dir not in sys.path:
    sys.path.append(current_dir)
if parent_dir not in sys.path:
    sys.path.append(parent_dir)

try:
    from app.parser import extract_pptx_content, extract_pdf_content
    from app.exporter import send_to_onenote
except ImportError:
    from parser import extract_pptx_content, extract_pdf_content
    from exporter import send_to_onenote

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("onenote-converter")

app = FastAPI(title="PowerPoint to OneNote Converter API")

# Configure CORS for frontend access
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"], # In production, restrict this to the frontend origin
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/api/health")
def health_check():
    return {"status": "healthy"}

@app.post("/api/parse")
async def parse_file(file: UploadFile = File(...)):
    """
    Endpoint to receive a PPTX or PDF file, parse it, and return its structured content.
    """
    filename_lower = file.filename.lower()
    if not (filename_lower.endswith(".pptx") or filename_lower.endswith(".ppt") or filename_lower.endswith(".pdf")):
        raise HTTPException(status_code=400, detail="Only .ppt, .pptx, and .pdf files are supported.")
    
    try:
        file_bytes = await file.read()
        logger.info(f"Parsing file: {file.filename} ({len(file_bytes)} bytes)")
        
        if filename_lower.endswith(".pdf"):
            slides_data = extract_pdf_content(file_bytes)
        else:
            slides_data = extract_pptx_content(file_bytes)
            
        return {
            "filename": file.filename,
            "slides": slides_data
        }
    except Exception as e:
        logger.error(f"Error parsing file: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Failed to parse file: {str(e)}")

@app.post("/api/export")
async def export_to_onenote(
    token: str = Form(...),
    title: str = Form(...),
    slides_json: str = Form(...)
):
    """
    Endpoint to compile slides structure (with edited text & images) and upload to OneNote.
    """
    try:
        slides = json.loads(slides_json)
        logger.info(f"Exporting presentation '{title}' with {len(slides)} slides to OneNote.")
        result = send_to_onenote(access_token=token, title=title, slides=slides)
        return {
            "success": True,
            "onenote_url": result.get("links", {}).get("oneNoteWebUrl", {}).get("href", ""),
            "client_url": result.get("links", {}).get("oneNoteClientUrl", {}).get("href", "")
        }
    except Exception as e:
        logger.error(f"Error exporting to OneNote: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))
