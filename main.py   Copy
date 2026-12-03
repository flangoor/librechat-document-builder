
import os
import uuid
from pathlib import PurePosixPath
from urllib.parse import quote

import httpx
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from fastapi.responses import JSONResponse

app = FastAPI(
    title="LibreChat Document Builder",
    version="0.1.0",
)

SUPABASE_URL = os.getenv("SUPABASE_URL", "").rstrip("/")
SUPABASE_SERVICE_ROLE_KEY = os.getenv("SUPABASE_SERVICE_ROLE_KEY", "")
SUPABASE_BUCKET = os.getenv("SUPABASE_BUCKET", "document-builder")
DOCUMENT_BUILDER_API_KEY = os.getenv("DOCUMENT_BUILDER_API_KEY", "")

MAX_FILE_SIZE = 50 * 1024 * 1024

ALLOWED_EXTENSIONS = {
    ".pdf", ".docx", ".xlsx", ".pptx", ".txt", ".csv"
}


def check_api_key(api_key: str | None):
    if not DOCUMENT_BUILDER_API_KEY:
        raise HTTPException(
            status_code=503,
            detail="API key is not configured"
        )

    if not api_key or api_key != DOCUMENT_BUILDER_API_KEY:
        raise HTTPException(
            status_code=401,
            detail="Invalid API key"
        )


def check_supabase_config():
    if not SUPABASE_URL or not SUPABASE_SERVICE_ROLE_KEY:
        raise HTTPException(
            status_code=503,
            detail="Storage service is not configured"
        )


def storage_headers():
    return {
        "Authorization": f"Bearer {SUPABASE_SERVICE_ROLE_KEY}",
        "apikey": SUPABASE_SERVICE_ROLE_KEY,
    }


def make_signed_url(signed_path: str) -> str:
    if signed_path.startswith("http://") or signed_path.startswith("https://"):
        return signed_path

    if signed_path.startswith("/storage/v1/"):
        return f"{SUPABASE_URL}{signed_path}"

    return f"{SUPABASE_URL}/storage/v1{signed_path}"


@app.get("/")
async def root():
    return {
        "service": "LibreChat Document Builder",
        "status": "running",
        "version": "0.1.0"
    }


@app.get("/health")
async def health():
    return {"status": "ok"}


@app.post("/files/upload")
async def upload_file(
    file: UploadFile = File(...),
    x_api_key: str | None = Header(default=None)
):
    check_api_key(x_api_key)
    check_supabase_config()

    filename = PurePosixPath(file.filename or "upload").name
    extension = PurePosixPath(filename).suffix.lower()

    if extension not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file type"
        )

    content = await file.read(MAX_FILE_SIZE + 1)

    if not content:
        raise HTTPException(status_code=400, detail="Empty file")

    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=413,
            detail="File exceeds the 50 MB limit"
        )

    safe_name = f"{uuid.uuid4().hex}{extension}"
    object_path = f"uploads/{safe_name}"

    encoded_path = quote(object_path, safe="/")
    encoded_bucket = quote(SUPABASE_BUCKET, safe="")

    upload_url = (
        f"{SUPABASE_URL}/storage/v1/object/"
        f"{encoded_bucket}/{encoded_path}"
    )

    headers = storage_headers()
    headers["Content-Type"] = (
        file.content_type or "application/octet-stream"
    )
    headers["x-upsert"] = "false"

    async with httpx.AsyncClient(timeout=60.0) as client:
        response = await client.post(
            upload_url,
            headers=headers,
            content=content
        )

        if response.status_code not in (200, 201):
            raise HTTPException(
                status_code=502,
                detail="Could not save file to storage"
            )

        sign_url = (
            f"{SUPABASE_URL}/storage/v1/object/sign/"
            f"{encoded_bucket}/{encoded_path}"
        )

        signed_response = await client.post(
            sign_url,
            headers={
                **storage_headers(),
                "Content-Type": "application/json"
            },
            json={"expiresIn": 3600}
        )

        if signed_response.status_code not in (200, 201):
            raise HTTPException(
                status_code=502,
                detail="File saved, but download link could not be created"
            )

    signed_path = signed_response.json().get("signedURL")

    if not signed_path:
        raise HTTPException(
            status_code=502,
            detail="Storage did not return a download link"
        )

    return JSONResponse({
        "status": "uploaded",
        "filename": filename,
        "file_id": object_path,
        "download_url": make_signed_url(signed_path),
        "url_expires_in_seconds": 3600
    })
