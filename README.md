# SlideNote: PowerPoint & PDF to OneNote Converter

SlideNote is a secure, user-friendly web application designed for students to extract slide content (titles, text, lists, tables, inline images, speaker notes) from PowerPoint (`.ppt`, `.pptx`) and PDF (`.pdf`) files and export them directly to Microsoft OneNote as structured, editable notebook pages.

![SlideNote Workspace Screenshot](frontend/dashboard_mockup.png)

## Features
- **Precise Slide Parsing & Layout Reconstruction**: Chronologically sorts and groups text lines and inline slide images using Python's `pdfplumber` and `python-pptx`.
- **Background Filtering**: Intelligently identifies and excludes slide background images while preserving diagram assets.
- **Multi-Column Aware**: Correctly clusters left-side and right-side layout content to prevent horizontal interleaving.
- **Dynamic Slide Preview & Editor**: Review and edit parsed slides, notes, and diagrams side-by-side inside a responsive glassmorphism workspace before exporting.
- **Local / MSAL Sign-Out**: Fast, secure Microsoft login and local logoff flows to protect privacy.
- **Privacy-first Architecture**: All uploaded files are processed in-memory and immediately destroyed.

## Folder Structure
```
onenote-converter/
├── frontend/                 # Static UI app
│   ├── index.html            # Main dashboard SPA
│   └── dashboard_mockup.png  # Interface screenshot
├── backend/                  # FastAPI app
│   ├── app/main.py           # API Router & server entry point
│   ├── app/parser.py         # pptx & pdf parsing engine
│   └── app/exporter.py       # OneNote Multipart exporter
├── vercel.json               # Vercel deployment configuration
└── requirements.txt          # Python dependencies
```

## Getting Started

### 1. Prerequisites
- Python 3.7+
- A Microsoft Account (personal or school) with Azure access.

### 2. Run the Backend
1. Navigate to the `backend` folder:
   ```bash
   cd backend
   ```
2. Create and activate a virtual environment:
   ```bash
   python -m venv venv
   source venv/bin/activate
   ```
3. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
4. Run the API server:
   ```bash
   uvicorn app.main:app --reload --port 8000
   ```

### 3. Setup Azure App Registration
To authenticate users and connect to Microsoft Graph:
1. Register a new single-page application (SPA) on the [Azure App Portal](https://portal.azure.com/).
2. Set the redirect URI to `http://localhost:5500` (for local development) and `https://your-app.vercel.app` (for production).
3. Select permissions: `User.Read`, `Notes.Create`, `Notes.ReadWrite`.
4. Copy your **Application (client) ID**.
5. Replace the client ID in `frontend/index.html` with your Client ID.

### 4. Run the Frontend
In another terminal, serve the frontend using a local HTTP server:
```bash
cd frontend
python -m http.server 5500
```
Open your browser and navigate to `http://localhost:5500`.

## Deplaying to Vercel
This repository is configured with a `vercel.json` file in the root for direct deployment to Vercel (deploying the static frontend and launching the FastAPI backend as Serverless Functions).

1. Install the Vercel CLI:
   ```bash
   npm install -g vercel
   ```
2. Deploy the project:
   ```bash
   vercel
   ```

## License
MIT License
