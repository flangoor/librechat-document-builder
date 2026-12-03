
import os
import uuid
import csv
import io
from pathlib import PurePosixPath
from urllib.parse import quote

import httpx
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from fastapi.responses import JSONResponse

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader


app = FastAPI(
    title="LibreChat Document Builder",
    version="0.2.0",
)

SUPABASE_URL = os.getenv("SUPABASE_URL", "").rstrip("/")
SUPABASE_SERVICE_ROLE_KEY = os.getenv("SUPABASE_SERVICE_ROLE_KEY", "")
SUPABASE_BUCKET = os.getenv("SUPABASE_BUCKET", "document-builder")
DOCUMENT_BUILDER_API_KEY = os.getenv("DOCUMENT_BUILDER_API_KEY", "")

MAX_FILE_SIZE = 50 * 1024 * 1024
MAX_OUTPUT_CHARS = 100000
MAX_ROWS_PER_SHEET = 1000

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


def extract_document(filename: str, content: bytes):
    extension = PurePosixPath(filename).suffix.lower()
    output = []

    try:
        if extension == ".pdf":
            reader = PdfReader(io.BytesIO(content))

            for index, page in enumerate(reader.pages[:100]):
                text = page.extract_text() or ""
                output.append(f"--- Page {index + 1} ---\n{text}")

        elif extension == ".docx":
            document = Document(io.BytesIO(content))

            for paragraph in document.paragraphs:
                if paragraph.text.strip():
                    output.append(paragraph.text)

            for table_index, table in enumerate(document.tables):
                output.append(f"\n--- Table {table_index + 1} ---")

                for row in table.rows:
                    output.append(
                        " | ".join(cell.text for cell in row.cells)
                    )

        elif extension == ".xlsx":
            workbook = load_workbook(
                io.BytesIO(content),
                read_only=True,
                data_only=True
            )

            for sheet in workbook.worksheets:
                output.append(f"\n--- Sheet: {sheet.title} ---")

                for row_index, row in enumerate(
                    sheet.iter_rows(values_only=True)
                ):
                    if row_index >= MAX_ROWS_PER_SHEET:
                        output.append("[Row limit reached]")
                        break

                    values = [
                        "" if value is None else str(value)
                        for value in row
                    ]

                    if any(values):
                        output.append(" | ".join(values))

            workbook.close()

        elif extension == ".pptx":
            presentation = Presentation(io.BytesIO(content))

            for index, slide in enumerate(presentation.slides):
                output.append(f"\n--- Slide {index + 1} ---")

                for shape in slide.shapes:
                    if shape.has_text_frame:
                        if shape.text.strip():
                            output.append(shape.text)

                    if shape.has_table:
                        for row in shape.table.rows:
                            output.append(
                                " | ".join(
                                    cell.text for cell in row.cells
                                )
                            )

        elif extension == ".txt":
            output.append(content.decode("utf-8-sig", errors="replace"))

        elif extension == ".csv":
            text_content = content.decode(
                "utf-8-sig",
                errors="replace"
            )

            reader = csv.reader(io.StringIO(text_content))

            for row_index, row in enumerate(reader):
                if row_index >= MAX_ROWS_PER_SHEET:
                    output.append("[Row limit reached]")
                    break

                output.append(" | ".join(row))

        else:
            raise HTTPException(
                status_code=400,
                detail="Unsupported file type"
            )

    except HTTPException:
        raise

    except Exception:
        raise HTTPException(
            status_code=422,
            detail="Could not extract document content. Check file format."
        )

    extracted_text = "\n".join(output)

    if not extracted_text.strip():
        raise HTTPException(
            status_code=422,
            detail="No readable text found in this document"
        )

    truncated = len(extracted_text) > MAX_OUTPUT_CHARS

    if truncated:
        extracted_text = extracted_text[:MAX_OUTPUT_CHARS]

    return {
        "filename": filename,
        "file_type": extension,
        "text": extracted_text,
        "characters": len(extracted_text),
        "truncated": truncated
    }


@app.get("/")
async def root():
    return {
        "service": "LibreChat Document Builder",
        "status": "running",
        "version": "0.2.0"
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


@app.get("/files/extract")
async def extract_stored_file(
    file_id: str,
    x_api_key: str | None = Header(default=None)
):
    check_api_key(x_api_key)
    check_supabase_config()

    if (
        not file_id.startswith("uploads/")
        or ".." in file_id
        or "\\" in file_id
    ):
        raise HTTPException(
            status_code=400,
            detail="Invalid file ID"
        )

    filename = PurePosixPath(file_id).name
    extension = PurePosixPath(filename).suffix.lower()

    if extension not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file type"
        )

    encoded_bucket = quote(SUPABASE_BUCKET, safe="")
    encoded_path = quote(file_id, safe="/")

    download_url = (
        f"{SUPABASE_URL}/storage/v1/object/"
        f"{encoded_bucket}/{encoded_path}"
    )

    async with httpx.AsyncClient(timeout=60.0) as client:
        response = await client.get(
            download_url,
            headers=storage_headers()
        )

    if response.status_code == 404:
        raise HTTPException(
            status_code=404,
            detail="File not found in storage"
        )

    if response.status_code != 200:
        raise HTTPException(
            status_code=502,
            detail="Could not retrieve file from storage"
        )

    if len(response.content) > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=413,
            detail="File exceeds the 50 MB limit"
        )

    result = extract_document(filename, response.content)

    return JSONResponse({
        "status": "extracted",
        "file_id": file_id,
        **result
    })
