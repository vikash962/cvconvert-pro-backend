import os
import tempfile
import subprocess
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from starlette.background import BackgroundTask
import uuid
from pdf2docx import Converter

app = FastAPI(title="CVConvert Pro Self-hosted Conversion API")

allowed = os.getenv("ALLOWED_ORIGINS", "*").split(",")
app.add_middleware(
    CORSMiddleware,
    allow_origins=[x.strip() for x in allowed if x.strip()],
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
)

MAX_BYTES = int(os.getenv("MAX_UPLOAD_MB", "25")) * 1024 * 1024

@app.get("/health")
def health():
    return {"status": "ok", "service": "cvconvert-self-hosted"}

async def save_upload(file: UploadFile, suffix: str) -> Path:
    name = (file.filename or "").lower()
    if not name.endswith(suffix):
        raise HTTPException(400, f"Please upload a {suffix} file.")
    data = await file.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise HTTPException(413, f"File exceeds {MAX_BYTES // (1024*1024)} MB limit.")
    if not data:
        raise HTTPException(400, "Uploaded file is empty.")
    fd, path = tempfile.mkstemp(suffix=suffix)
    os.close(fd)
    p = Path(path)
    p.write_bytes(data)
    return p

@app.post("/convert/pdf-to-docx")
async def pdf_to_docx(file: UploadFile = File(...)):
    src = await save_upload(file, ".pdf")
    out = src.with_suffix(".docx")
    try:
        cv = Converter(str(src))
        try:
            # CV/resume PDFs often contain aligned text blocks that can be
            # incorrectly inferred as borderless tables. Disable stream-table
            # inference while retaining detection of visibly bordered tables.
            cv.convert(
                str(out),
                start=0,
                end=None,
                parse_lattice_table=True,
                parse_stream_table=False,
                list_not_table=True,
                multi_processing=False,
            )
        finally:
            cv.close()
        if not out.exists() or out.stat().st_size == 0:
            raise RuntimeError("PDF conversion did not produce a Word document.")
        filename = Path(file.filename or "converted.pdf").stem + ".docx"
        return FileResponse(
            out,
            filename=filename,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            background=BackgroundTask(out.unlink, missing_ok=True),
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(500, f"PDF to Word conversion failed: {str(exc)[:300]}")
    finally:
        try: src.unlink(missing_ok=True)
        except Exception: pass

@app.post("/convert/docx-to-pdf")
async def docx_to_pdf(file: UploadFile = File(...)):
    src = await save_upload(file, ".docx")
    outdir = src.parent
    try:
        proc = subprocess.run(
            [
                "libreoffice",
                f"-env:UserInstallation=file:///tmp/lo-profile-{uuid.uuid4().hex}",
                "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(src),
            ],
            capture_output=True, text=True, timeout=120
        )
        out = src.with_suffix(".pdf")
        if proc.returncode != 0 or not out.exists() or out.stat().st_size == 0:
            msg = (proc.stderr or proc.stdout or "LibreOffice conversion failed.")[:300]
            raise RuntimeError(msg)
        filename = Path(file.filename or "converted.docx").stem + ".pdf"
        return FileResponse(
            out,
            filename=filename,
            media_type="application/pdf",
            background=BackgroundTask(out.unlink, missing_ok=True),
        )
    except HTTPException:
        raise
    except subprocess.TimeoutExpired:
        raise HTTPException(504, "Conversion timed out. Try a smaller document.")
    except Exception as exc:
        raise HTTPException(500, f"Word to PDF conversion failed: {str(exc)[:300]}")
    finally:
        try: src.unlink(missing_ok=True)
        except Exception: pass
