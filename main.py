import os
import subprocess
import tempfile
import uuid
import re
import shutil
import urllib.parse
import urllib.request
import urllib.error
import json
import time
from pathlib import Path

import fitz  # PyMuPDF
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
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


# --- Full-document CV translation (DOCX and selectable-text PDF) ---
SUPPORTED_TRANSLATION_LANGUAGES = {
    "en", "es", "pt", "de", "fr", "hi", "it", "ru", "nl", "pl", "zh", "ja", "ar", "tr",
    "bn", "bg", "hr", "cs", "da", "fi", "el", "gu", "he", "hu", "id", "kn", "ko", "ml",
    "mr", "ms", "no", "fa", "pa", "ro", "sr", "sk", "sl", "sw", "sv", "tl", "ta", "te",
    "th", "uk", "ur", "vi",
}


def _translation_chunks(text: str, limit: int = 430):
    words = text.split()
    chunks, current = [], ""
    for word in words:
        candidate = (current + " " + word).strip()
        if len(candidate) > limit and current:
            chunks.append(current)
            current = word
        else:
            current = candidate
    if current:
        chunks.append(current)
    return chunks


def _translate_cv_text(text: str, source: str, target: str) -> str:
    """Translate text with MyMemory and return actionable provider errors.

    Set MYMEMORY_EMAIL in the Render environment to associate requests with an
    email address and obtain the provider's higher daily free quota. This is not
    an API key. The variable is optional.
    """
    translated = []
    email = os.getenv("MYMEMORY_EMAIL", "").strip()
    for chunk in _translation_chunks(text):
        query = {"q": chunk, "langpair": f"{source}|{target}"}
        if email:
            query["de"] = email
        params = urllib.parse.urlencode(query)
        request = urllib.request.Request(
            "https://api.mymemory.translated.net/get?" + params,
            headers={"User-Agent": "CVConvertPro/1.1 (resume translation)"},
        )
        data = None
        last_error = None
        for attempt in range(3):
            try:
                with urllib.request.urlopen(request, timeout=30) as response:
                    data = json.loads(response.read().decode("utf-8"))
                break
            except urllib.error.HTTPError as exc:
                body = exc.read().decode("utf-8", errors="replace")[:500]
                if exc.code == 429:
                    raise RuntimeError(
                        "MyMemory free translation quota/rate limit reached (HTTP 429). "
                        "Set MYMEMORY_EMAIL in Render Environment or retry after the quota resets."
                    ) from exc
                if exc.code >= 500 and attempt < 2:
                    last_error = exc
                    time.sleep(1.5 * (attempt + 1))
                    continue
                raise RuntimeError(f"MyMemory translation service returned HTTP {exc.code}: {body}") from exc
            except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as exc:
                last_error = exc
                if attempt < 2:
                    time.sleep(1.5 * (attempt + 1))
                    continue
                raise RuntimeError(
                    f"Could not reach MyMemory translation service after 3 attempts: {exc}"
                ) from exc
        if data is None:
            raise RuntimeError(f"MyMemory translation service unavailable: {last_error}")
        if data.get("responseStatus") != 200:
            details = data.get("responseDetails") or "Translation service rejected a section of this CV."
            raise RuntimeError(f"MyMemory response {data.get('responseStatus')}: {details}")
        translated.append(data.get("responseData", {}).get("translatedText", chunk))
        time.sleep(0.12)
    return " ".join(translated)


def _iter_doc_paragraphs(container):
    for paragraph in container.paragraphs:
        yield paragraph
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from _iter_doc_paragraphs(cell)


def _translate_doc_paragraph(paragraph, source: str, target: str):
    original = paragraph.text
    if not original or not original.strip():
        return
    result = _translate_cv_text(original, source, target)
    # Keep paragraph style, bullets, alignment and spacing. The translated text
    # uses the first run's character style; mixed inline formatting may simplify.
    if paragraph.runs:
        paragraph.runs[0].text = result
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(result)


def _cleanup_translation_files(paths):
    for item in paths:
        try:
            Path(item).unlink(missing_ok=True)
        except Exception:
            pass


@app.post("/translate/cv")
async def translate_complete_cv(
    file: UploadFile = File(...),
    target_language: str = Form(...),
    source_language: str = Form("auto"),
    output_format: str = Form("docx"),
):
    original_name = file.filename or "Resume"
    lower_name = original_name.lower()
    if not (lower_name.endswith(".docx") or lower_name.endswith(".pdf")):
        raise HTTPException(400, "Please upload a PDF or DOCX resume.")
    if target_language not in SUPPORTED_TRANSLATION_LANGUAGES:
        raise HTTPException(400, "Target language is not supported.")
    if output_format not in {"docx", "pdf"}:
        raise HTTPException(400, "Choose DOCX or PDF output.")

    source_suffix = ".pdf" if lower_name.endswith(".pdf") else ".docx"
    src = await save_upload(file, source_suffix)
    work_docx = src.with_name(src.stem + "_source.docx") if source_suffix == ".pdf" else src
    translated_docx = src.with_name(src.stem + "_translated.docx")
    translated_pdf = translated_docx.with_suffix(".pdf")
    cleanup = [src, translated_docx]
    if work_docx != src:
        cleanup.append(work_docx)
    try:
        if source_suffix == ".pdf":
            from pdf2docx import Converter
            converter = Converter(str(src))
            try:
                converter.convert(str(work_docx), start=0, end=None)
            finally:
                converter.close()

        doc = Document(str(work_docx))
        paragraphs = list(_iter_doc_paragraphs(doc))
        # Include headers and footers in language detection and translation.
        header_footer_paragraphs = []
        for section in doc.sections:
            for part in (section.header, section.footer, section.first_page_header, section.first_page_footer):
                header_footer_paragraphs.extend(list(_iter_doc_paragraphs(part)))
        all_paragraphs = paragraphs + header_footer_paragraphs
        sample = "\n".join(p.text for p in all_paragraphs if p.text.strip())
        if len(sample.strip()) < 20:
            raise HTTPException(422, "Could not extract selectable text. Scanned PDFs need OCR and are not supported yet.")

        if source_language == "auto":
            try:
                from langdetect import detect
                detected = detect(sample[:12000]).lower().replace("_", "-")
                # langdetect can return regional/legacy tags; normalize them to
                # the language codes exposed by the CV Convertor selectors.
                detected = {
                    "zh-cn": "zh", "zh-tw": "zh", "zh-hans": "zh", "zh-hant": "zh",
                    "iw": "he", "in": "id", "no-nyn": "no", "fil": "tl",
                }.get(detected, detected)
                if "-" in detected:
                    detected = detected.split("-", 1)[0]
            except Exception as exc:
                raise HTTPException(422, "Could not detect the CV language. Please select it manually.") from exc
        else:
            detected = source_language
        if detected not in SUPPORTED_TRANSLATION_LANGUAGES:
            raise HTTPException(422, f"Detected language '{detected}' is not supported. Please select the source language manually.")
        if detected == target_language:
            raise HTTPException(400, "The CV already appears to be in the selected target language.")

        for paragraph in all_paragraphs:
            _translate_doc_paragraph(paragraph, detected, target_language)
        doc.core_properties.title = "Translated CV"
        doc.save(str(translated_docx))

        base = Path(original_name).stem
        if output_format == "docx":
            return FileResponse(
                translated_docx,
                filename=f"{base}_{target_language}.docx",
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                background=BackgroundTask(_cleanup_translation_files, cleanup),
            )

        proc = subprocess.run(
            ["libreoffice", f"-env:UserInstallation=file:///tmp/lo-profile-{uuid.uuid4().hex}", "--headless", "--convert-to", "pdf", "--outdir", str(src.parent), str(translated_docx)],
            capture_output=True, text=True, timeout=120,
        )
        if proc.returncode != 0 or not translated_pdf.exists() or translated_pdf.stat().st_size == 0:
            raise RuntimeError((proc.stderr or proc.stdout or "Could not create translated PDF.")[:300])
        cleanup.append(translated_pdf)
        return FileResponse(
            translated_pdf,
            filename=f"{base}_{target_language}.pdf",
            media_type="application/pdf",
            background=BackgroundTask(_cleanup_translation_files, cleanup),
        )
    except HTTPException:
        _cleanup_translation_files(cleanup)
        raise
    except subprocess.TimeoutExpired:
        _cleanup_translation_files(cleanup)
        raise HTTPException(504, "CV translation timed out. Try a smaller document.")
    except Exception as exc:
        _cleanup_translation_files(cleanup)
        raise HTTPException(500, f"CV translation failed: {str(exc)[:300]}")
