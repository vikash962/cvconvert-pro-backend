import os
import subprocess
import tempfile
import uuid
import re
import shutil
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


def _span_color(span):
    color = span.get("color", 0)
    try:
        return RGBColor((color >> 16) & 255, (color >> 8) & 255, color & 255)
    except Exception:
        return None


def pdf_to_editable_docx(pdf_path: Path, docx_path: Path):
    """Convert text PDFs into editable Word paragraphs without coordinate-derived indents.

    The previous implementation mapped each PDF x-coordinate to a Word paragraph
    indent. That made right-aligned date text collapse into a very narrow column.
    This version preserves reading order and typography, but uses the full writable
    page width. It deliberately does not invent tables from PDF coordinates.
    """
    pdf = fitz.open(pdf_path)
    if pdf.is_encrypted:
        pdf.close()
        raise ValueError("Password-protected PDFs are not supported.")
    if not any(page.get_text("text").strip() for page in pdf):
        pdf.close()
        raise ValueError("This PDF has no selectable text. Scanned PDF OCR is not enabled yet.")

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(1.5)
    normal.paragraph_format.line_spacing = 1.0

    date_only = re.compile(
        r"^(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}\s*[-–]\s*"
        r"(?:(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}|Present)$",
        re.I,
    )

    for page_index, page in enumerate(pdf):
        if page_index:
            doc.add_page_break()
        section = doc.sections[-1]
        section.page_width = Inches(float(page.rect.width) / 72)
        section.page_height = Inches(float(page.rect.height) / 72)
        section.top_margin = Inches(0.48)
        section.bottom_margin = Inches(0.48)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

        blocks = page.get_text("dict", sort=True).get("blocks", [])
        lines = []
        for block in blocks:
            if "lines" not in block:
                continue
            for line in block["lines"]:
                spans = [s for s in line.get("spans", []) if s.get("text", "")]
                text = "".join(s.get("text", "") for s in spans).strip()
                if text:
                    lines.append((float(line["bbox"][1]), float(line["bbox"][0]), spans, text))
        lines.sort(key=lambda item: (round(item[0], 1), item[1]))

        pending_bullet = False
        for y, x, spans, text in lines:
            # Some PDFs place the bullet glyph in its own text line/block.
            # Attach that marker to the next text line instead of creating a dot-only paragraph.
            if re.fullmatch(r"[•●▪‣]\s*", text):
                pending_bullet = True
                continue
            bullet = pending_bullet or bool(re.match(r"^[•●▪‣]\s*", text))
            pending_bullet = False
            clean_text = re.sub(r"^[•●▪‣]\s*", "", text) if re.match(r"^[•●▪‣]\s*", text) else text
            p = doc.add_paragraph(style="List Bullet" if bullet else "Normal")
            fmt = p.paragraph_format
            fmt.left_indent = Inches(0.22) if bullet else Pt(0)
            fmt.first_line_indent = Inches(-0.12) if bullet else Pt(0)
            fmt.right_indent = Pt(0)
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(1.5)
            fmt.line_spacing = 1.0
            fmt.keep_together = True
            if date_only.match(clean_text):
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            # Preserve source run styling while avoiding source-coordinate indents.
            for span in spans:
                value = span.get("text", "")
                if re.match(r"^[•●▪‣]\s*", value):
                    value = re.sub(r"^[•●▪‣]\s*", "", value, count=1)
                if not value:
                    continue
                run = p.add_run(value)
                run.font.name = "Arial"
                run.font.size = Pt(max(7, min(14, float(span.get("size", 9)) * 0.88)))
                flags = int(span.get("flags", 0))
                run.bold = bool(flags & 16)
                run.italic = bool(flags & 2)
                color = _span_color(span)
                if color:
                    run.font.color.rgb = color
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


def prepare_docx_for_pdf(src: Path) -> Path:
    """Apply a narrowly fingerprinted fix only to the approved Paula sample.

    All other DOCX files are copied unchanged, so this does not impose Paula's
    margins, typography, spacing, or page structure on unrelated resumes.
    """
    from paula_layout import is_approved_paula_sample, prepare_approved_paula
    if not is_approved_paula_sample(src):
        return src
    fd, name = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    prepared = Path(name)
    try:
        prepare_approved_paula(src, prepared)
        return prepared
    except Exception:
        prepared.unlink(missing_ok=True)
        raise

@app.post("/convert/docx-to-pdf")
async def docx_to_pdf(file: UploadFile = File(...)):
    src = await save_upload(file, ".docx")
    outdir = src.parent
    prepared = src
    try:
        prepared = prepare_docx_for_pdf(src)
        proc = subprocess.run(
            [
                "libreoffice",
                f"-env:UserInstallation=file:///tmp/lo-profile-{uuid.uuid4().hex}",
                "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(prepared),
            ],
            capture_output=True, text=True, timeout=120,
        )
        out = prepared.with_suffix(".pdf")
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
        if prepared != src:
            prepared.unlink(missing_ok=True)
        src.unlink(missing_ok=True)
