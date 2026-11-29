import hmac
import os
import re
import tempfile
from pathlib import Path
from io import BytesIO

from dotenv import load_dotenv

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from starlette.middleware.sessions import SessionMiddleware

from freight_processor import process_files, validate_source_headers


# --------------------------------------------------
# 1. LOAD ENVIRONMENT VARIABLES
# --------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent

# Vercel environment variables must take priority over .env
load_dotenv(BASE_DIR / ".env", override=False)


# --------------------------------------------------
# 2. APPLICATION CONFIGURATION
# --------------------------------------------------

APP_PASSWORD = os.getenv("FREIGHT_APP_PASSWORD", "").strip()
SESSION_SECRET = os.getenv("SESSION_SECRET", "").strip()

# Production frontend domain
PRODUCTION_FRONTEND = (
    "https://vikrantfreightautomation-frontend.vercel.app"
)

# Read frontend origins from environment variable
FRONTEND_ORIGIN_RAW = os.getenv("FRONTEND_ORIGIN", "")

# Handle commas, spaces and newlines safely
ENV_ORIGINS = [
    origin.strip().rstrip("/")
    for origin in re.split(r"[\s,]+", FRONTEND_ORIGIN_RAW)
    if origin.strip()
]

# Always allow production frontend and local development
ALLOWED_ORIGINS = list(set(
    ENV_ORIGINS + [
        PRODUCTION_FRONTEND,
        "http://localhost:5500",
        "http://127.0.0.1:5500",
    ]
))

COOKIE_SECURE = (
    os.getenv("COOKIE_SECURE", "true").strip().lower() == "true"
)

try:
    MAX_FILE_MB = int(os.getenv("MAX_FILE_MB", "25").strip())
except (ValueError, TypeError):
    MAX_FILE_MB = 25

MAX_FILE_BYTES = MAX_FILE_MB * 1024 * 1024

ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}


# --------------------------------------------------
# 3. FASTAPI APPLICATION
# --------------------------------------------------

app = FastAPI(
    title="Vikrant Freight Automation API",
    version="2.0.2"
)


# --------------------------------------------------
# 4. SESSION MIDDLEWARE
# --------------------------------------------------

if SESSION_SECRET:
    app.add_middleware(
        SessionMiddleware,
        secret_key=SESSION_SECRET,
        session_cookie="vikrant_freight_session",
        same_site="none" if COOKIE_SECURE else "lax",
        https_only=COOKIE_SECURE,
        max_age=8 * 60 * 60,
    )


# --------------------------------------------------
# 5. CORS MIDDLEWARE
# --------------------------------------------------

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "Authorization"],
    expose_headers=[
        "Content-Disposition",
        "X-Freight-Total",
        "X-Freight-Matched",
        "X-Freight-Not-Found",
    ],
    max_age=600,
)


# --------------------------------------------------
# 6. AUTHENTICATION VALIDATION
# --------------------------------------------------

def require_login(request: Request):

    if not APP_PASSWORD or not SESSION_SECRET:
        raise HTTPException(
            status_code=503,
            detail="Server authentication is not configured."
        )

    if not request.session.get("authenticated"):
        raise HTTPException(
            status_code=401,
            detail="Please sign in to continue."
        )


# --------------------------------------------------
# 7. EXCEL FILE VALIDATION
# --------------------------------------------------

async def read_upload(upload: UploadFile, label: str) -> bytes:

    suffix = Path(upload.filename or "").suffix.lower()

    if suffix not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"{label} must be an .xlsx or .xlsm Excel file."
        )

    data = await upload.read(MAX_FILE_BYTES + 1)

    if not data:
        raise HTTPException(
            status_code=400,
            detail=f"{label} is empty."
        )

    if len(data) > MAX_FILE_BYTES:
        raise HTTPException(
            status_code=413,
            detail=f"{label} exceeds the {MAX_FILE_MB} MB limit."
        )

    return data


# --------------------------------------------------
# 8. HEALTH CHECK
# --------------------------------------------------

@app.get("/api/health")
def health():

    return {
        "status": "ok",
        "service": "Vikrant Freight Automation"
    }


# --------------------------------------------------
# 9. LOGIN API
# --------------------------------------------------

@app.post("/api/login")
def login(payload: dict, request: Request):

    if not APP_PASSWORD or not SESSION_SECRET:
        raise HTTPException(
            status_code=503,
            detail="Authentication is not configured by the administrator."
        )

    supplied = str(payload.get("password", ""))

    if not hmac.compare_digest(supplied, APP_PASSWORD):
        raise HTTPException(
            status_code=401,
            detail="Incorrect password. Please try again."
        )

    request.session["authenticated"] = True

    return {
        "authenticated": True,
        "message": "Login successful"
    }


# --------------------------------------------------
# 10. CHECK LOGIN SESSION
# --------------------------------------------------

@app.get("/api/me")
def me(request: Request):

    require_login(request)

    return {
        "authenticated": True
    }


# --------------------------------------------------
# 11. LOGOUT API
# --------------------------------------------------

@app.post("/api/logout")
def logout(request: Request):

    if SESSION_SECRET:
        request.session.clear()

    return {
        "authenticated": False,
        "message": "Logged out successfully"
    }


# --------------------------------------------------
# 12. FREIGHT PROCESSING API
# --------------------------------------------------

@app.post("/api/process")
async def process(
    request: Request,
    month_dump: UploadFile = File(...),
    master_file: UploadFile = File(...),
):

    require_login(request)

    month_bytes = await read_upload(
        month_dump,
        "Month Dump"
    )

    master_bytes = await read_upload(
        master_file,
        "Master File"
    )

    month_suffix = Path(
        month_dump.filename or "month_dump.xlsx"
    ).suffix.lower()

    output_name = "Updated_Month_Dump" + month_suffix

    try:

        with tempfile.TemporaryDirectory(
            prefix="vikrant_freight_"
        ) as temp_dir:

            temp = Path(temp_dir)

            month_path = temp / (
                "month_dump" + month_suffix
            )

            master_suffix = Path(
                master_file.filename or "master.xlsx"
            ).suffix.lower()

            master_path = temp / (
                "master_file" + master_suffix
            )

            output_path = temp / output_name

            month_path.write_bytes(month_bytes)
            master_path.write_bytes(master_bytes)

            try:

                validate_source_headers(
                    month_path,
                    master_path
                )

                metrics = process_files(
                    month_path,
                    master_path,
                    output_path
                )

            except ValueError as exc:

                raise HTTPException(
                    status_code=422,
                    detail=str(exc)
                ) from exc

            except Exception as exc:

                raise HTTPException(
                    status_code=422,
                    detail=f"Unable to process the workbooks: {exc}"
                ) from exc

            output_bytes = output_path.read_bytes()

        headers = {
            "Content-Disposition": (
                f'attachment; filename="{output_name}"'
            ),
            "X-Freight-Total": str(metrics["total"]),
            "X-Freight-Matched": str(metrics["matched"]),
            "X-Freight-Not-Found": str(metrics["not_found"]),
        }

        media_type = (
            "application/vnd.ms-excel.sheet.macroEnabled.12"
            if month_suffix == ".xlsm"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        return StreamingResponse(
            BytesIO(output_bytes),
            media_type=media_type,
            headers=headers
        )

    except HTTPException:
        raise

    except Exception as exc:

        raise HTTPException(
            status_code=500,
            detail=f"Processing failed: {exc}"
        ) from exc