# PowerPoint to OneNote Converter

A secure, user-friendly web application designed for students to extract slide content (titles, text, lists, tables, images, speaker notes) from PowerPoint (`.ppt`, `.pptx`) files and export them directly to Microsoft OneNote as fully editable notebook pages.

## Features
- **Secure File Parsing**: Ephemeral, in-memory `.pptx` file parsing using Python's `python-pptx` library.
- **Dynamic Slide Preview & Editor**: Review and edit parsed slide contents, images, and notes inside a split-screen dashboard before exporting.
- **Microsoft Graph Integration**: Directly uploads presentation assets to Microsoft OneNote using the Graph multipart page-creation API.
- **Privacy-first Architecture**: All uploaded files are processed in-memory and immediately destroyed.

## Folder Structure
```
onenote-converter/
├── frontend/                 # React UI app
│   └── index.html            # Main SPA dashboard
├── backend/                  # FastAPI app
│   ├── app/main.py           # API Router & server entry point
│   ├── app/parser.py         # pptx parsing engine
│   └── app/exporter.py       # OneNote Multipart exporter
└── requirements.txt          # Python dependencies
```

## Getting Started

### 1. Prerequisites
- Python 3.10+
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
2. Set the redirect URI to `http://localhost:5500`.
3. Select permissions: `User.Read`, `Notes.Create`, `Notes.ReadWrite`.
4. Copy your **Application (client) ID**.
5. Replace `"YOUR_MICROSOFT_CLIENT_ID_HERE"` inside `frontend/index.html` with your Client ID.

### 4. Run the Frontend
In another terminal, serve the frontend using a local HTTP server:
```bash
cd frontend
python -m http.server 5500
```
Open your browser and navigate to `http://localhost:5500`.

## License
MIT License
