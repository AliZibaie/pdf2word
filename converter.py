from __future__ import annotations

import io
from dataclasses import dataclass
import os
from pathlib import Path
import sys
from typing import Iterable

# Use pymupdf directly and expose it as fitz to avoid fitz deprecation banner.
import pymupdf

sys.modules.setdefault("fitz", pymupdf)
from pdf2docx import Converter

from docx_postprocess import make_media_editable


HIGH_FIDELITY_SETTINGS = {
    # Keep vector graphics as separate clipped pictures whenever possible.
    "clip_image_res_ratio": 5.0,
    "min_svg_gap_dx": 8.0,
    "min_svg_gap_dy": 1.0,
    "min_svg_w": 1.0,
    "min_svg_h": 1.0,
    "shape_min_dimension": 1.0,
    "float_image_ignorable_gap": 3.0,
    "parse_lattice_table": True,
    "parse_stream_table": True,
    "ignore_page_error": True,
}


@dataclass(frozen=True)
class ConversionResult:
    pdf_path: Path
    docx_path: Path
    success: bool
    method: str
    error: str | None = None


def find_pdfs(project_root: Path, recursive: bool = False) -> list[Path]:
    """Return PDF files inside project root (optionally recursive)."""
    if recursive:
        pdfs: list[Path] = []
        for root, dirs, files in os.walk(project_root, topdown=True, followlinks=False):
            # Skip hidden/system-like folders to reduce noisy scans and avoid junction traps.
            dirs[:] = [d for d in dirs if not d.startswith(".") and d.lower() not in {"node_modules", "__pycache__"}]
            for file_name in files:
                if file_name.lower().endswith(".pdf"):
                    pdfs.append(Path(root) / file_name)
        return sorted(pdfs)
    return sorted([p for p in project_root.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"])


def is_likely_scanned_pdf(pdf_path: Path, sample_pages: int = 5) -> bool:
    """
    Detect scanned PDFs by checking whether sampled pages contain extractable text.
    If no text exists on sampled pages, we treat it as image-based/scanned.
    """
    with pymupdf.open(pdf_path) as doc:
        if doc.page_count == 0:
            return False
        pages_to_check = min(sample_pages, doc.page_count)
        for page_index in range(pages_to_check):
            text = doc.load_page(page_index).get_text().strip()
            if text:
                return False
    return True


def word_automation_available() -> bool:
    try:
        import win32com.client  # noqa: F401
        return True
    except Exception:
        return False


def ocr_pdf_to_docx(pdf_path: Path, docx_path: Path, ocr_lang: str = "eng") -> None:
    """
    OCR each PDF page and write recognized text + editable page image to DOCX.
    Page image is inserted as a normal picture object (not page background).
    """
    from docx import Document
    from docx.shared import Inches, Pt
    from PIL import Image
    import pytesseract

    output_doc = Document()
    with pymupdf.open(pdf_path) as doc:
        for page_index in range(doc.page_count):
            page = doc.load_page(page_index)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(2.0, 2.0), alpha=False)
            image_bytes = pix.tobytes("png")
            image = Image.open(io.BytesIO(image_bytes))
            page_text = pytesseract.image_to_string(image, lang=ocr_lang).strip()

            output_doc.add_heading(f"Page {page_index + 1}", level=2)

            # Keep visual content as an editable picture object in the document body.
            paragraph = output_doc.add_paragraph()
            run = paragraph.add_run()
            width_in = min(6.5, max(1.0, page.rect.width / 72.0))
            run.add_picture(io.BytesIO(image_bytes), width=Inches(width_in))
            paragraph.paragraph_format.space_after = Pt(8)

            output_doc.add_paragraph(page_text if page_text else "[No text detected on this page]")
            if page_index != doc.page_count - 1:
                output_doc.add_page_break()

    output_doc.save(docx_path)
    make_media_editable(docx_path)


def convert_with_pdf2docx(pdf_path: Path, docx_path: Path) -> None:
    cv = Converter(str(pdf_path))
    try:
        cv.convert(str(docx_path), start=0, end=None, **HIGH_FIDELITY_SETTINGS)
    finally:
        cv.close()
    # Keep design-sized images behind text; still ensure they are unlocked/selectable.
    make_media_editable(docx_path, force_in_front=False)


def convert_pdf_to_docx(
    pdf_path: Path,
    docx_path: Path,
    use_ocr: bool = False,
    force_ocr: bool = False,
    ocr_lang: str = "eng",
) -> ConversionResult:
    """
    Convert one PDF to DOCX.

    Prefer Microsoft Word automation for designed PDFs (full-page artwork + text overlays).
    Fall back to pdf2docx, then OCR when requested.
    """
    if force_ocr:
        try:
            ocr_pdf_to_docx(pdf_path, docx_path, ocr_lang=ocr_lang)
            return ConversionResult(pdf_path=pdf_path, docx_path=docx_path, success=True, method="ocr")
        except Exception as exc:  # noqa: BLE001
            return ConversionResult(
                pdf_path=pdf_path,
                docx_path=docx_path,
                success=False,
                method="ocr",
                error=str(exc),
            )

    if use_ocr and is_likely_scanned_pdf(pdf_path):
        try:
            ocr_pdf_to_docx(pdf_path, docx_path, ocr_lang=ocr_lang)
            return ConversionResult(pdf_path=pdf_path, docx_path=docx_path, success=True, method="ocr")
        except Exception as exc:  # noqa: BLE001
            return ConversionResult(
                pdf_path=pdf_path,
                docx_path=docx_path,
                success=False,
                method="ocr",
                error=str(exc),
            )

    # Primary path: Word fidelity rebuild (editable design picture + editable text boxes).
    if word_automation_available():
        try:
            from word_fidelity import convert_pdf_with_word

            convert_pdf_with_word(pdf_path, docx_path)
            return ConversionResult(pdf_path=pdf_path, docx_path=docx_path, success=True, method="word-fidelity")
        except Exception as word_exc:  # noqa: BLE001
            try:
                convert_with_pdf2docx(pdf_path, docx_path)
                return ConversionResult(
                    pdf_path=pdf_path,
                    docx_path=docx_path,
                    success=True,
                    method="pdf2docx-fallback",
                )
            except Exception as pdf_exc:  # noqa: BLE001
                if use_ocr:
                    try:
                        ocr_pdf_to_docx(pdf_path, docx_path, ocr_lang=ocr_lang)
                        return ConversionResult(
                            pdf_path=pdf_path,
                            docx_path=docx_path,
                            success=True,
                            method="ocr-fallback",
                        )
                    except Exception as ocr_exc:  # noqa: BLE001
                        return ConversionResult(
                            pdf_path=pdf_path,
                            docx_path=docx_path,
                            success=False,
                            method="word+pdf2docx+ocr",
                            error=f"word: {word_exc} | pdf2docx: {pdf_exc} | ocr: {ocr_exc}",
                        )
                return ConversionResult(
                    pdf_path=pdf_path,
                    docx_path=docx_path,
                    success=False,
                    method="word+pdf2docx",
                    error=f"word: {word_exc} | pdf2docx: {pdf_exc}",
                )

    # No Word available: pdf2docx path.
    try:
        convert_with_pdf2docx(pdf_path, docx_path)
        return ConversionResult(pdf_path=pdf_path, docx_path=docx_path, success=True, method="pdf2docx")
    except Exception as exc:  # noqa: BLE001
        if use_ocr:
            try:
                ocr_pdf_to_docx(pdf_path, docx_path, ocr_lang=ocr_lang)
                return ConversionResult(pdf_path=pdf_path, docx_path=docx_path, success=True, method="ocr-fallback")
            except Exception as ocr_exc:  # noqa: BLE001
                return ConversionResult(
                    pdf_path=pdf_path,
                    docx_path=docx_path,
                    success=False,
                    method="pdf2docx+ocr-fallback",
                    error=f"pdf2docx error: {exc} | ocr error: {ocr_exc}",
                )
        return ConversionResult(
            pdf_path=pdf_path,
            docx_path=docx_path,
            success=False,
            method="pdf2docx",
            error=str(exc),
        )


def convert_all_pdfs(
    project_root: Path,
    overwrite: bool = False,
    recursive: bool = False,
    use_ocr: bool = False,
    force_ocr: bool = False,
    ocr_lang: str = "eng",
) -> Iterable[ConversionResult]:
    """Convert project PDFs to DOCX files with matching names."""
    for pdf_path in find_pdfs(project_root, recursive=recursive):
        docx_path = pdf_path.with_suffix(".docx")
        if docx_path.exists() and not overwrite:
            yield ConversionResult(
                pdf_path=pdf_path,
                docx_path=docx_path,
                success=False,
                method="skip-existing",
                error="Output DOCX already exists. Run with --overwrite to replace it.",
            )
            continue
        yield convert_pdf_to_docx(
            pdf_path,
            docx_path,
            use_ocr=use_ocr,
            force_ocr=force_ocr,
            ocr_lang=ocr_lang,
        )
