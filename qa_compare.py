from __future__ import annotations

"""Visual QA loop helper: compare source PDF page render vs Word-exported DOCX render."""

from pathlib import Path
import json

import pymupdf
from PIL import Image, ImageChops, ImageStat


def render_pdf(path: Path, out: Path, zoom: float = 2.5) -> Path:
    doc = pymupdf.open(path)
    page = doc[0]
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    out.parent.mkdir(parents=True, exist_ok=True)
    pix.save(out)
    doc.close()
    return out


def export_docx_to_pdf(docx: Path, out_pdf: Path) -> Path:
    import win32com.client

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        document = word.Documents.Open(str(docx.resolve()), ReadOnly=True)
        document.ExportAsFixedFormat(str(out_pdf.resolve()), 17)
        document.Close(False)
    finally:
        word.Quit()
    return out_pdf


def similarity(img_a: Path, img_b: Path, diff_out: Path | None = None) -> dict:
    a = Image.open(img_a).convert("RGB")
    b = Image.open(img_b).convert("RGB")
    a = a.resize(b.size)
    diff = ImageChops.difference(a, b)
    mean = sum(ImageStat.Stat(diff).mean) / 3.0
    score = max(0.0, 1.0 - mean / 255.0)
    if diff_out is not None:
        diff.point(lambda x: min(255, x * 8)).save(diff_out)
    return {"mean_abs_diff": round(mean, 3), "similarity_pct": round(score * 100, 2)}


def inspect_docx(docx: Path) -> dict:
    import win32com.client

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        document = word.Documents.Open(str(docx.resolve()), ReadOnly=True)
        pics = []
        texts = []
        for i in range(1, document.Shapes.Count + 1):
            shape = document.Shapes(i)
            t = int(shape.Type)
            if t == 13:
                pics.append(shape.Name)
            elif t == 17:
                texts.append(shape.Name)
        document.Close(False)
    finally:
        word.Quit()
    return {
        "pictures": pics,
        "picture_count": len(pics),
        "textbox_count": len(texts),
        "has_design": any("Design" in n for n in pics),
        "has_photo": any("Photo" in n for n in pics),
    }


def main() -> None:
    root = Path(__file__).resolve().parent
    qa = root / "_qa"
    pdf = root / "AliZibaie.pdf"
    docx = root / "AliZibaie.docx"
    if not pdf.exists() or not docx.exists():
        raise SystemExit("AliZibaie.pdf/docx not found in project root")

    pdf_png = render_pdf(pdf, qa / "qa_pdf.png")
    exported = export_docx_to_pdf(docx, qa / "qa_docx.pdf")
    docx_png = render_pdf(exported, qa / "qa_docx.png")
    sim = similarity(pdf_png, docx_png, qa / "qa_diff.png")
    info = inspect_docx(docx)
    report = {"similarity": sim, "docx": info}
    (qa / "qa_report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(json.dumps(report, indent=2))


if __name__ == "__main__":
    main()
