import os
import subprocess
import tempfile
import uuid
from pathlib import Path

import fitz  # PyMuPDF
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from starlette.background import BackgroundTask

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
        raise HTTPException(413, f"File exceeds {MAX_BYTES // (1024 * 1024)} MB limit.")
    if not data:
        raise HTTPException(400, "Uploaded file is empty.")
    fd, path = tempfile.mkstemp(suffix=suffix)
    os.close(fd)
    p = Path(path)
    p.write_bytes(data)
    return p


def _font_size(line, default=10.0):
    sizes = [span.get("size", default) for span in line.get("spans", []) if span.get("text", "").strip()]
    return max(6.0, min(28.0, sum(sizes) / len(sizes))) if sizes else default


def _line_text(line):
    return "".join(span.get("text", "") for span in line.get("spans", []))


def pdf_to_editable_docx(pdf_path: Path, docx_path: Path):
    """Rebuild PDF text as editable Word paragraphs, not inferred tables.

    This layout-first path uses PDF text coordinates and font spans. It is intended
    for text-based PDFs; scanned PDFs need OCR and are not silently image-wrapped.
    """
    pdf = fitz.open(pdf_path)
    if pdf.is_encrypted:
        pdf.close()
        raise ValueError("Password-protected PDFs are not supported.")
    if not any(page.get_text("text").strip() for page in pdf):
        pdf.close()
        raise ValueError("This PDF has no selectable text. Scanned PDF OCR is not enabled yet.")

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.32)
    section.bottom_margin = Inches(0.32)
    section.left_margin = Inches(0.32)
    section.right_margin = Inches(0.32)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(8.5)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0

    for page_index, page in enumerate(pdf):
        if page_index:
            doc.add_page_break()
        page_width = float(page.rect.width)
        # Use text blocks and their original vertical order. No tables are created.
        blocks = page.get_text("dict", sort=True).get("blocks", [])
        line_items = []
        for block in blocks:
            if "lines" not in block:
                continue
            for line in block["lines"]:
                text = _line_text(line)
                if not text.strip():
                    continue
                bbox = line.get("bbox", block.get("bbox", (36, 36, page_width - 36, 48)))
                line_items.append((bbox[1], bbox[0], bbox[2], line, text))

        line_items.sort(key=lambda item: (round(item[0], 1), item[1]))
        for y0, x0, x1, line, text in line_items:
            p = doc.add_paragraph()
            # Translate PDF horizontal placement into editable paragraph indentation.
            p.paragraph_format.left_indent = Pt(max(0, min(420, x0 - 30)))
            p.paragraph_format.right_indent = Pt(max(0, min(180, page_width - x1 - 24)))
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 0.9
            p.paragraph_format.keep_together = True

            spans = line.get("spans", [])
            for span in spans:
                value = span.get("text", "")
                if not value:
                    continue
                run = p.add_run(value)
                run.font.name = "Arial"
                run.font.size = Pt(_font_size({"spans": [span]}) * 0.9)
                flags = int(span.get("flags", 0))
                run.bold = bool(flags & 16)
                run.italic = bool(flags & 2)
                color = span.get("color", 0)
                if color not in (None, 0):
                    try:
                        run.font.color.rgb = RGBColor((color >> 16) & 255, (color >> 8) & 255, color & 255)
                    except Exception:
                        pass
        # Keep page dimensions close to the source PDF's page size.
        section.page_width = Inches(float(page.rect.width) / 72)
        section.page_height = Inches(float(page.rect.height) / 72)
    pdf.close()
    doc.save(docx_path)


@app.post("/convert/pdf-to-docx")
async def pdf_to_docx(file: UploadFile = File(...)):
    src = await save_upload(file, ".pdf")
    out = src.with_suffix(".docx")
    try:
        pdf_to_editable_docx(src, out)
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
        src.unlink(missing_ok=True)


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
            capture_output=True, text=True, timeout=120,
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
        src.unlink(missing_ok=True)
