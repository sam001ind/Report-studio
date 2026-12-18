import io
import os
import hmac
import pandas as pd
from fastapi import FastAPI, UploadFile, File, HTTPException, Header, Request
from fastapi.middleware.cors import CORSMiddleware

app = FastAPI()

_raw_origins = os.getenv(
    "ALLOWED_ORIGINS",
    "http://localhost:5173,http://127.0.0.1:5173,https://sam001ind.github.io"
)
ALLOWED_ORIGINS = [o.strip() for o in _raw_origins.split(",") if o.strip()]
API_SHARED_SECRET = os.getenv("BACKEND_API_SECRET", "").strip()
ALLOW_LOCAL_NOAUTH = os.getenv("ALLOW_LOCAL_NOAUTH", "false").strip().lower() == "true"
MAX_UPLOAD_BYTES = 50 * 1024 * 1024  # 50 MB ceiling
UPLOAD_CHUNK_BYTES = 1024 * 1024  # 1 MB streaming read chunks

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["GET", "POST"],
    allow_headers=["Authorization", "Content-Type"],
)


def _verify_auth(authorization: str | None) -> None:
    if not API_SHARED_SECRET:
        if ALLOW_LOCAL_NOAUTH:
            return
        raise HTTPException(
            status_code=503,
            detail="Backend upload authentication is not configured (set BACKEND_API_SECRET or ALLOW_LOCAL_NOAUTH=true for local dev).",
        )
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="Missing bearer authentication token.")
    token = authorization[7:].strip()
    if not hmac.compare_digest(token, API_SHARED_SECRET):
        raise HTTPException(status_code=403, detail="Invalid authentication token.")


async def _read_bounded_upload(file: UploadFile) -> bytes:
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await file.read(UPLOAD_CHUNK_BYTES)
        if not chunk:
            break
        total += len(chunk)
        if total > MAX_UPLOAD_BYTES:
            raise HTTPException(status_code=413, detail="Uploaded file exceeds 50 MB limit.")
        chunks.append(chunk)
    return b"".join(chunks)


@app.get("/api/hello")
def read_root():
    return {"message": "OpsGrid Workbench API is running."}


@app.post("/api/upload")
async def upload_file(
    request: Request,
    file: UploadFile = File(...),
    authorization: str | None = Header(default=None),
):
    _verify_auth(authorization)
    content_length = request.headers.get("content-length")
    if content_length and content_length.isdigit() and int(content_length) > MAX_UPLOAD_BYTES + 1024 * 1024:
        raise HTTPException(status_code=413, detail="Uploaded payload exceeds 50 MB limit.")
    try:
        contents = await _read_bounded_upload(file)

        safe_name = os.path.basename(file.filename or "upload")
        filename = safe_name.lower()

        if filename.endswith(".csv"):
            df = pd.read_csv(io.BytesIO(contents))
        elif filename.endswith(".xlsx") or filename.endswith(".xls"):
            df = pd.read_excel(io.BytesIO(contents))
        elif filename.endswith(".json"):
            df = pd.read_json(io.BytesIO(contents))
        else:
            raise HTTPException(status_code=400, detail="Unsupported file format. Please upload CSV, Excel, or JSON.")

        df.columns = df.columns.str.strip()
        df = df.fillna("")

        records = df.to_dict(orient="records")
        columns = list(df.columns)

        return {
            "filename": safe_name,
            "rows": len(records),
            "cols": len(columns),
            "columns": columns,
            "data": records,
        }
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(status_code=500, detail="Error parsing uploaded file.")
