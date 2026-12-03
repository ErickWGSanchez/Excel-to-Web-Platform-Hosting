"""
FastAPI application entry point.

Routes for phase one:
  GET  /              -> home page, list of uploads
  GET  /upload        -> upload form
  POST /upload        -> handle file upload, run extraction, store, redirect
  GET  /preview/{id}  -> show everything we extracted from a given upload

Run locally with:
  uvicorn app.main:app --reload
"""

from __future__ import annotations
from pathlib import Path
from typing import Annotated

from fastapi import FastAPI, Request, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from app.extractors import extract_excel
from app.storage import (
    init_db,
    create_upload,
    get_upload,
    list_uploads,
    save_extraction,
    get_extraction,
)


# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent.parent
UPLOADS_DIR = BASE_DIR / "data" / "uploads"
TEMPLATES_DIR = BASE_DIR / "app" / "templates"
STATIC_DIR = BASE_DIR / "static"

UPLOADS_DIR.mkdir(parents=True, exist_ok=True)

ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}


# ---------------------------------------------------------------------------
# App setup
# ---------------------------------------------------------------------------

app = FastAPI(title="Dashboard Portal — Prototype")
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
templates = Jinja2Templates(directory=TEMPLATES_DIR)


@app.on_event("startup")
def _startup() -> None:
    init_db()


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------


@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    uploads = list_uploads()
    return templates.TemplateResponse(
        "home.html", {"request": request, "uploads": uploads}
    )


@app.get("/upload", response_class=HTMLResponse)
def upload_form(request: Request):
    return templates.TemplateResponse("upload.html", {"request": request})


@app.post("/upload")
async def upload_file(file: Annotated[UploadFile, File()]):
    # 1. Validate extension
    suffix = Path(file.filename or "").suffix.lower()
    if suffix not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{suffix}'. Allowed: {sorted(ALLOWED_EXTENSIONS)}",
        )

    # 2. Save the file to disk
    upload_id_placeholder = file.filename  # used only for a readable disk name
    stored_path = UPLOADS_DIR / f"{upload_id_placeholder}"
    # Avoid clobbering files with the same name across uploads
    if stored_path.exists():
        stem = stored_path.stem
        i = 1
        while True:
            candidate = UPLOADS_DIR / f"{stem}_{i}{suffix}"
            if not candidate.exists():
                stored_path = candidate
                break
            i += 1

    contents = await file.read()
    stored_path.write_bytes(contents)

    # 3. Record the upload, run the extractor, persist the result
    upload_id = create_upload(filename=file.filename or stored_path.name,
                              stored_path=stored_path)
    try:
        result = extract_excel(stored_path)
    except Exception as e:
        # Roll back the on-disk file and re-raise as a 400 so the user sees it.
        stored_path.unlink(missing_ok=True)
        raise HTTPException(
            status_code=400,
            detail=f"Could not parse the Excel file: {type(e).__name__}: {e}",
        )

    save_extraction(upload_id, result)

    return RedirectResponse(url=f"/preview/{upload_id}", status_code=303)


@app.get("/preview/{upload_id}", response_class=HTMLResponse)
def preview(request: Request, upload_id: str):
    upload = get_upload(upload_id)
    if not upload:
        raise HTTPException(status_code=404, detail="Upload not found")

    extraction = get_extraction(upload_id)
    if not extraction:
        raise HTTPException(status_code=404, detail="Extraction not found")

    return templates.TemplateResponse(
        "preview.html",
        {
            "request": request,
            "upload": upload,
            "extraction": extraction,
        },
    )
