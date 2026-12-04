import os
import io
import csv
import uuid
import re
from datetime import datetime
from zoneinfo import ZoneInfo
from pathlib import PurePosixPath
from urllib.parse import quote

import httpx

from fastapi import (
    FastAPI,
    File,
    Header,
    HTTPException,
    UploadFile
)
from fastapi.responses import JSONResponse

from pydantic import BaseModel, Field

from docx import Document
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from pptx import Presentation
from pptx.util import Inches, Pt
from pypdf import PdfReader


# ==========================================
# CONFIGURATION
# ==========================================

app = FastAPI(
    title="LibreChat Document Builder",
    version="0.3.0"
)

SUPABASE_URL = os.getenv("SUPABASE_URL", "").rstrip("/")
SUPABASE_SERVICE_ROLE_KEY = os.getenv(
    "SUPABASE_SERVICE_ROLE_KEY", ""
)
SUPABASE_BUCKET = os.getenv(
    "SUPABASE_BUCKET", "document-builder"
)
DOCUMENT_BUILDER_API_KEY = os.getenv(
    "DOCUMENT_BUILDER_API_KEY", ""
)

MAX_FILE_SIZE = 50 * 1024 * 1024
MAX_OUTPUT_CHARS = 100000
MAX_ROWS_PER_SHEET = 1000

ALLOWED_EXTENSIONS = {
    ".pdf",
    ".docx",
    ".xlsx",
    ".pptx",
    ".txt",
    ".csv"
}


# ==========================================
# SECURITY AND STORAGE HELPERS
# ==========================================

def build_download_filename(
    document_type: str,
    title: str,
    extension: str
):

    date = datetime.now(
        ZoneInfo("Asia/Hong_Kong")
    ).strftime("%Y%m%d")

    subject = re.sub(
        r"[^\w-]+",
        "_",
        title.strip(),
        flags=re.UNICODE
    ).strip("_-")

    subject = subject[:70] or "Untitled"

    return (
        f"{date}_{document_type}_"
        f"{subject}_v01.{extension}"
    )


def check_api_key(api_key: str | None):

    if not DOCUMENT_BUILDER_API_KEY:
        raise HTTPException(
            status_code=503,
            detail="API key is not configured"
        )

    if (
        not api_key
        or api_key != DOCUMENT_BUILDER_API_KEY
    ):
        raise HTTPException(
            status_code=401,
            detail="Invalid API key"
        )


def check_supabase_config():

    if (
        not SUPABASE_URL
        or not SUPABASE_SERVICE_ROLE_KEY
    ):
        raise HTTPException(
            status_code=503,
            detail="Storage service is not configured"
        )


def storage_headers():

    return {
        "Authorization": (
            f"Bearer {SUPABASE_SERVICE_ROLE_KEY}"
        ),
        "apikey": SUPABASE_SERVICE_ROLE_KEY
    }


def make_signed_url(signed_path: str) -> str:

    if signed_path.startswith(
        ("http://", "https://")
    ):
        return signed_path

    if signed_path.startswith("/storage/v1/"):
        return f"{SUPABASE_URL}{signed_path}"

    return f"{SUPABASE_URL}/storage/v1{signed_path}"


async def save_generated_file(
    filename: str,
    content: bytes,
    content_type: str
):

    check_supabase_config()

    object_path = (
        f"generated/{uuid.uuid4().hex}_{filename}"
    )

    encoded_path = quote(object_path, safe="/")
    encoded_bucket = quote(
        SUPABASE_BUCKET,
        safe=""
    )

    upload_url = (
        f"{SUPABASE_URL}/storage/v1/object/"
        f"{encoded_bucket}/{encoded_path}"
    )

    headers = storage_headers()
    headers["Content-Type"] = content_type
    headers["x-upsert"] = "false"

    async with httpx.AsyncClient(
        timeout=60.0
    ) as client:

        response = await client.post(
            upload_url,
            headers=headers,
            content=content
        )

        if response.status_code not in (200, 201):
            raise HTTPException(
                status_code=502,
                detail="Could not save generated file"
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
                detail="File saved but download link failed"
            )

    signed_path = signed_response.json().get(
        "signedURL"
    )

    if not signed_path:
        raise HTTPException(
            status_code=502,
            detail="Storage did not return download link"
        )

    download_url = make_signed_url(signed_path)
    download_url += (
        "&" if "?" in download_url else "?"
    ) + f"download={quote(filename)}"

    return {
        "status": "generated",
        "filename": filename,
        "file_id": object_path,
        "download_url": download_url,
        "url_expires_in_seconds": 3600
    }


def safe_excel_value(value):

    if isinstance(value, str):
        if value.startswith(("=", "+", "-", "@")):
            return "'" + value

    return value


# ==========================================
# DOCUMENT EXTRACTION
# ==========================================

def extract_document(
    filename: str,
    content: bytes
):

    extension = PurePosixPath(
        filename
    ).suffix.lower()

    output = []

    try:

        # PDF
        if extension == ".pdf":

            reader = PdfReader(
                io.BytesIO(content)
            )

            for index, page in enumerate(
                reader.pages[:100]
            ):

                text = page.extract_text() or ""

                output.append(
                    f"--- Page {index + 1} ---\n{text}"
                )

        # WORD
        elif extension == ".docx":

            document = Document(
                io.BytesIO(content)
            )

            for paragraph in document.paragraphs:

                if paragraph.text.strip():
                    output.append(paragraph.text)

            for table_index, table in enumerate(
                document.tables
            ):

                output.append(
                    f"\n--- Table {table_index + 1} ---"
                )

                for row in table.rows:

                    output.append(
                        " | ".join(
                            cell.text for cell in row.cells
                        )
                    )

        # EXCEL
        elif extension == ".xlsx":

            workbook = load_workbook(
                io.BytesIO(content),
                read_only=True,
                data_only=True
            )

            for sheet in workbook.worksheets:

                output.append(
                    f"\n--- Sheet: {sheet.title} ---"
                )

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
                        output.append(
                            " | ".join(values)
                        )

            workbook.close()

        # POWERPOINT
        elif extension == ".pptx":

            presentation = Presentation(
                io.BytesIO(content)
            )

            for index, slide in enumerate(
                presentation.slides
            ):

                output.append(
                    f"\n--- Slide {index + 1} ---"
                )

                for shape in slide.shapes:

                    if shape.has_text_frame:

                        if shape.text.strip():
                            output.append(shape.text)

                    if shape.has_table:

                        for row in shape.table.rows:

                            output.append(
                                " | ".join(
                                    cell.text
                                    for cell in row.cells
                                )
                            )

        # TXT
        elif extension == ".txt":

            output.append(
                content.decode(
                    "utf-8-sig",
                    errors="replace"
                )
            )

        # CSV
        elif extension == ".csv":

            text_content = content.decode(
                "utf-8-sig",
                errors="replace"
            )

            reader = csv.reader(
                io.StringIO(text_content)
            )

            for row_index, row in enumerate(reader):

                if row_index >= MAX_ROWS_PER_SHEET:
                    output.append("[Row limit reached]")
                    break

                output.append(
                    " | ".join(row)
                )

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
            detail=(
                "Could not extract document content. "
                "Check file format."
            )
        )

    extracted_text = "\n".join(output)

    if not extracted_text.strip():

        raise HTTPException(
            status_code=422,
            detail="No readable text found"
        )

    truncated = (
        len(extracted_text) > MAX_OUTPUT_CHARS
    )

    if truncated:
        extracted_text = extracted_text[
            :MAX_OUTPUT_CHARS
        ]

    return {
        "filename": filename,
        "file_type": extension,
        "text": extracted_text,
        "characters": len(extracted_text),
        "truncated": truncated
    }


# ==========================================
# API ROOT AND HEALTH
# ==========================================

@app.get("/")
async def root():

    return {
        "service": "LibreChat Document Builder",
        "status": "running",
        "version": "0.3.0"
    }


@app.get("/health")
async def health():

    return {
        "status": "ok"
    }


# ==========================================
# FILE UPLOAD
# ==========================================

@app.post("/files/upload")
async def upload_file(
    file: UploadFile = File(...),
    x_api_key: str | None = Header(default=None)
):

    check_api_key(x_api_key)
    check_supabase_config()

    filename = PurePosixPath(
        file.filename or "upload"
    ).name

    extension = PurePosixPath(
        filename
    ).suffix.lower()

    if extension not in ALLOWED_EXTENSIONS:

        raise HTTPException(
            status_code=400,
            detail="Unsupported file type"
        )

    content = await file.read(
        MAX_FILE_SIZE + 1
    )

    if not content:

        raise HTTPException(
            status_code=400,
            detail="Empty file"
        )

    if len(content) > MAX_FILE_SIZE:

        raise HTTPException(
            status_code=413,
            detail="File exceeds the 50 MB limit"
        )

    safe_name = (
        f"{uuid.uuid4().hex}{extension}"
    )

    object_path = f"uploads/{safe_name}"

    encoded_path = quote(
        object_path,
        safe="/"
    )

    encoded_bucket = quote(
        SUPABASE_BUCKET,
        safe=""
    )

    upload_url = (
        f"{SUPABASE_URL}/storage/v1/object/"
        f"{encoded_bucket}/{encoded_path}"
    )

    headers = storage_headers()

    headers["Content-Type"] = (
        file.content_type
        or "application/octet-stream"
    )

    headers["x-upsert"] = "false"

    async with httpx.AsyncClient(
        timeout=60.0
    ) as client:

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
                detail=(
                    "File saved but download link "
                    "could not be created"
                )
            )

    signed_path = signed_response.json().get(
        "signedURL"
    )

    if not signed_path:

        raise HTTPException(
            status_code=502,
            detail="Storage did not return download link"
        )

    return JSONResponse({

        "status": "uploaded",
        "filename": filename,
        "file_id": object_path,
        "download_url": make_signed_url(signed_path),
        "url_expires_in_seconds": 3600

    })


# ==========================================
# EXTRACT STORED FILE
# ==========================================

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

    filename = PurePosixPath(
        file_id
    ).name

    extension = PurePosixPath(
        filename
    ).suffix.lower()

    if extension not in ALLOWED_EXTENSIONS:

        raise HTTPException(
            status_code=400,
            detail="Unsupported file type"
        )

    encoded_bucket = quote(
        SUPABASE_BUCKET,
        safe=""
    )

    encoded_path = quote(
        file_id,
        safe="/"
    )

    download_url = (
        f"{SUPABASE_URL}/storage/v1/object/"
        f"{encoded_bucket}/{encoded_path}"
    )

    async with httpx.AsyncClient(
        timeout=60.0
    ) as client:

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
            detail="Could not retrieve file"
        )

    if len(response.content) > MAX_FILE_SIZE:

        raise HTTPException(
            status_code=413,
            detail="File exceeds the 50 MB limit"
        )

    result = extract_document(
        filename,
        response.content
    )

    return JSONResponse({

        "status": "extracted",
        "file_id": file_id,
        **result

    })

# ==========================================
# REQUEST MODELS FOR OFFICE GENERATION
# ==========================================

class TableData(BaseModel):

    headers: list[str] = Field(
        default_factory=list,
        max_length=50
    )

    rows: list[list[str]] = Field(
        default_factory=list,
        max_length=1000
    )


class WordRequest(BaseModel):

    title: str = Field(
        default="Business Report",
        max_length=200
    )

    paragraphs: list[str] = Field(
        default_factory=list,
        max_length=100
    )

    tables: list[TableData] = Field(
        default_factory=list,
        max_length=20
    )


class ExcelSheet(BaseModel):

    name: str = Field(
        default="Sheet1",
        max_length=31
    )

    headers: list[str] = Field(
        default_factory=list,
        max_length=50
    )

    rows: list[list[str]] = Field(
        default_factory=list,
        max_length=1000
    )


class ExcelRequest(BaseModel):

    title: str = Field(
        default="Business Data",
        max_length=200
    )

    sheets: list[ExcelSheet] = Field(
        default_factory=list,
        max_length=20
    )


class PowerPointSlide(BaseModel):

    title: str = Field(
        default="Slide",
        max_length=200
    )

    bullets: list[str] = Field(
        default_factory=list,
        max_length=30
    )


class PowerPointRequest(BaseModel):

    title: str = Field(
        default="Business Presentation",
        max_length=200
    )

    slides: list[PowerPointSlide] = Field(
        default_factory=list,
        max_length=50
    )


# ==========================================
# GENERATE WORD DOCUMENT
# ==========================================

@app.post("/files/generate/docx")
async def generate_word(
    request: WordRequest,
    x_api_key: str | None = Header(default=None)
):

    check_api_key(x_api_key)
    check_supabase_config()

    document = Document()

    document.add_heading(
        request.title,
        level=0
    )

    for paragraph in request.paragraphs:

        document.add_paragraph(
            paragraph
        )

    for table_data in request.tables:

        column_count = max(
            len(table_data.headers),
            max(
                (
                    len(row)
                    for row in table_data.rows
                ),
                default=0
            )
        )

        if column_count == 0:
            continue

        table = document.add_table(
            rows=0,
            cols=column_count
        )

        table.style = "Table Grid"

        if table_data.headers:

            cells = table.add_row().cells

            for index, value in enumerate(
                table_data.headers
            ):

                cells[index].text = value

        for row in table_data.rows:

            cells = table.add_row().cells

            for index, value in enumerate(
                row[:column_count]
            ):

                cells[index].text = value

    output = io.BytesIO()

    document.save(output)

    return await save_generated_file(

        build_download_filename(
            "Report",
            request.title,
            "docx"
        ),

        output.getvalue(),

        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    )


# ==========================================
# GENERATE EXCEL WORKBOOK
# ==========================================

@app.post("/files/generate/xlsx")
async def generate_excel(
    request: ExcelRequest,
    x_api_key: str | None = Header(default=None)
):

    check_api_key(x_api_key)
    check_supabase_config()

    if not request.sheets:

        raise HTTPException(
            status_code=400,
            detail="At least one worksheet is required"
        )

    workbook = Workbook()

    workbook.remove(
        workbook.active
    )

    for sheet_data in request.sheets:

        sheet_name = (
            sheet_data.name.strip()
            or "Sheet"
        )[:31]

        original_name = sheet_name
        counter = 1

        while sheet_name in workbook.sheetnames:

            suffix = f"_{counter}"

            sheet_name = (
                original_name[:31-len(suffix)]
                + suffix
            )

            counter += 1

        sheet = workbook.create_sheet(
            title=sheet_name
        )

        if sheet_data.headers:

            sheet.append([
                safe_excel_value(value)
                for value in sheet_data.headers
            ])

        for row in sheet_data.rows:

            sheet.append([
                safe_excel_value(value)
                for value in row
            ])

        if sheet.max_column:

            for column in sheet.columns:

                column_letter = (
                    column[0].column_letter
                )

                max_length = max(
                    (
                        len(str(cell.value or ""))
                        for cell in column
                    ),
                    default=10
                )

                sheet.column_dimensions[
                    column_letter
                ].width = min(
                    max(max_length + 2, 12),
                    40
                )

            if (
                sheet.max_row >= 1
                and sheet_data.headers
            ):

                for cell in sheet[1]:

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF"
                    )

                    cell.fill = PatternFill(
                        start_color="305496",
                        end_color="305496",
                        fill_type="solid"
                    )

    output = io.BytesIO()

    workbook.save(output)

    return await save_generated_file(

        build_download_filename(
            "Analysis",
            request.title,
            "xlsx"
        ),

        output.getvalue(),

        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    )

# ==========================================
# GENERATE POWERPOINT PRESENTATION
# ==========================================

@app.post("/files/generate/pptx")
async def generate_powerpoint(
    request: PowerPointRequest,
    x_api_key: str | None = Header(default=None)
):

    check_api_key(x_api_key)
    check_supabase_config()

    presentation = Presentation()

    # Title slide
    title_layout = presentation.slide_layouts[0]

    title_slide = presentation.slides.add_slide(
        title_layout
    )

    title_slide.shapes.title.text = (
        request.title
    )

    # Content slides
    for slide_data in request.slides:

        slide = presentation.slides.add_slide(
            presentation.slide_layouts[1]
        )

        slide.shapes.title.text = (
            slide_data.title
        )

        body = slide.placeholders[1].text_frame

        body.clear()

        for index, bullet in enumerate(
            slide_data.bullets
        ):

            paragraph = (
                body.paragraphs[0]
                if index == 0
                else body.add_paragraph()
            )

            paragraph.text = bullet
            paragraph.level = 0
            paragraph.font.size = Pt(20)

    output = io.BytesIO()

    presentation.save(output)

    return await save_generated_file(

        build_download_filename(
            "Presentation",
            request.title,
            "pptx"
        ),

        output.getvalue(),

        "application/vnd.openxmlformats-officedocument.presentationml.presentation"

    )
