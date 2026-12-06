from __future__ import annotations

import argparse
import logging
import sys
import warnings
from pathlib import Path

# pdf2docx internally imports fitz and can emit a known deprecation warning.
warnings.filterwarnings("ignore", message="The `fitz` API is deprecated.*")

from converter import convert_all_pdfs, find_pdfs


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert PDF files to Word (.docx) with best-possible layout fidelity."
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Overwrite existing .docx files with the same base name.",
    )
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Search for PDF files in subfolders too.",
    )
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="Enable OCR for scanned PDFs and as fallback if normal conversion fails.",
    )
    parser.add_argument(
        "--force-ocr",
        action="store_true",
        help="Force OCR for every PDF (slower, text-only fidelity).",
    )
    parser.add_argument(
        "--ocr-lang",
        default="eng",
        help="OCR language(s) for Tesseract, e.g. eng or eng+fas. Default: eng",
    )
    parser.add_argument(
        "--log-file",
        default="conversion.log",
        help="Path to conversion log file (default: conversion.log).",
    )
    return parser.parse_args()


def configure_logger(log_path: Path) -> logging.Logger:
    logger = logging.getLogger("pdf2word")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    logger.propagate = False

    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    return logger


def main() -> int:
    args = parse_args()
    project_root = Path(__file__).resolve().parent
    log_path = (project_root / args.log_file).resolve()
    logger = configure_logger(log_path)
    pdf_files = find_pdfs(project_root, recursive=args.recursive)

    if not pdf_files:
        search_scope = "project root and subfolders" if args.recursive else "project root"
        print(f"No PDF files found in {search_scope}.")
        logger.info("No PDF files found in %s", search_scope)
        return 0

    print(f"Found {len(pdf_files)} PDF file(s). Starting conversion...")
    print("-" * 72)
    logger.info(
        "Start conversion | files=%s | recursive=%s | overwrite=%s | ocr=%s | force_ocr=%s | ocr_lang=%s",
        len(pdf_files),
        args.recursive,
        args.overwrite,
        args.ocr,
        args.force_ocr,
        args.ocr_lang,
    )

    success_count = 0
    fail_count = 0

    for result in convert_all_pdfs(
        project_root,
        overwrite=args.overwrite,
        recursive=args.recursive,
        use_ocr=args.ocr,
        force_ocr=args.force_ocr,
        ocr_lang=args.ocr_lang,
    ):
        rel_pdf = result.pdf_path.relative_to(project_root)
        rel_docx = result.docx_path.relative_to(project_root)
        if result.success:
            success_count += 1
            print(f"[OK]   {rel_pdf} -> {rel_docx} ({result.method})")
            logger.info("OK | %s -> %s | method=%s", rel_pdf, rel_docx, result.method)
        else:
            fail_count += 1
            print(f"[FAIL] {rel_pdf} -> {rel_docx} ({result.method})")
            if result.error:
                print(f"       Reason: {result.error}")
            logger.error("FAIL | %s -> %s | method=%s | error=%s", rel_pdf, rel_docx, result.method, result.error)

    print("-" * 72)
    print(f"Done. Success: {success_count} | Failed: {fail_count}")
    print(f"Log file: {log_path}")
    logger.info("Completed conversion | success=%s | fail=%s", success_count, fail_count)

    return 0 if fail_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
