import logging
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from typing import List
import json

from app.parser import extract_pptx_content
from app.exporter import send_to_onenote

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
async def parse_pptx(file: UploadFile = File(...)):
    """
    Endpoint to receive a PPTX file, parse it, and return its structured slide content.
    """
    if not (file.filename.endswith(".pptx") or file.filename.endswith(".ppt")):
        raise HTTPException(status_code=400, detail="Only .ppt and .pptx files are supported.")
    
    try:
        file_bytes = await file.read()
        logger.info(f"Parsing file: {file.filename} ({len(file_bytes)} bytes)")
        slides_data = extract_pptx_content(file_bytes)
        return {
            "filename": file.filename,
            "slides": slides_data
        }
    except Exception as e:
        logger.error(f"Error parsing PPTX: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Failed to parse PowerPoint file: {str(e)}")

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
