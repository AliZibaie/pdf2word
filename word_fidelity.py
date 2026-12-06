from __future__ import annotations

from pathlib import Path
from typing import Any

import pymupdf

from formula_detect import insert_word_equation, is_formula
from image_seg import extract_embedded_images, segment_design_images
from text_style import is_bold_font, normalize_text, reading_order, resolve_font


def _rgb_int_to_word_bgr(color_int: int) -> int:
    """Convert PDF RGB int (0xRRGGBB) to Word ColorFormat RGB (0xBBGGRR)."""
    r = (color_int >> 16) & 255
    g = (color_int >> 8) & 255
    b = color_int & 255
    return r + (g << 8) + (b << 16)


def _extract_page_design_image(doc: pymupdf.Document, page: pymupdf.Page, out_path: Path) -> Path:
    """Prefer the embedded full-page design image. Fall back to page render."""
    page_area = abs(page.rect.get_area()) or 1.0

    best = None
    best_area = -1.0
    for img in page.get_image_info(xrefs=True):
        bbox = pymupdf.Rect(img["bbox"])
        area = abs(bbox.get_area())
        if area > best_area:
            best_area = area
            best = img

    if best is not None and best_area / page_area >= 0.85:
        xref = best.get("xref")
        if xref:
            extract = doc.extract_image(xref)
            ext = extract.get("ext", "png")
            target = out_path.with_suffix(f".{ext}")
            target.write_bytes(extract["image"])
            return target

    pix = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), alpha=False)
    target = out_path.with_suffix(".png")
    pix.save(target)
    return target


def _iter_text_spans(page: pymupdf.Page) -> list[dict[str, Any]]:
    spans: list[dict[str, Any]] = []
    data = page.get_text("dict")
    for block in data.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                text = (span.get("text") or "").replace("\x00", "").strip("\n")
                if not text.strip():
                    continue
                x0, y0, x1, y1 = span.get("bbox", (0, 0, 0, 0))
                spans.append(
                    {
                        "text": text,
                        "bbox": (float(x0), float(y0), float(x1), float(y1)),
                        "size": float(span.get("size") or 11.0),
                        "font": span.get("font") or "",
                        "color": int(span.get("color") or 0),
                    }
                )
    return spans


def _apply_text_direction(rng, text: str) -> None:
    """Force RTL for Persian and LTR for English in a Word Range."""
    order = reading_order(text)
    pf = rng.ParagraphFormat
    try:
        pf.ReadingOrder = 0 if order == "rtl" else 1
    except Exception:
        pass
    try:
        pf.BiDi = True if order == "rtl" else False
    except Exception:
        pass
    try:
        pf.Alignment = 2 if order == "rtl" else 0
    except Exception:
        pass


def _add_picture(doc, path: Path, left: float, top: float, width: float, height: float, name: str, wrap_type: int, z: int):
    picture = doc.Shapes.AddPicture(
        FileName=str(path),
        LinkToFile=False,
        SaveWithDocument=True,
        Left=left,
        Top=top,
        Width=width,
        Height=height,
    )
    picture.WrapFormat.Type = wrap_type
    picture.ZOrder(z)
    picture.LockAspectRatio = False
    picture.Name = name
    return picture


def convert_pdf_with_word(pdf_path: Path, docx_path: Path, work_dir: Path | None = None) -> dict[str, Any]:
    """
    High-fidelity conversion using Microsoft Word automation:
    - language-aware fonts (Persian -> B Nazanin, English -> Arial)
    - RTL/LTR reading order
    - formulas become Word equations when detected
    - traditional CV separates photos from design artwork
    """
    import win32com.client

    pdf_path = Path(pdf_path).resolve()
    docx_path = Path(docx_path).resolve()
    work_dir = Path(work_dir or (docx_path.parent / "_qa" / "word_build")).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    created = None
    stats = {
        "pages": doc.page_count,
        "textboxes": 0,
        "pictures": 0,
        "equations": 0,
        "fa_spans": 0,
        "en_spans": 0,
    }

    try:
        created = word.Documents.Add()

        for page_index in range(doc.page_count):
            page = doc.load_page(page_index)
            width_pt = float(page.rect.width)
            height_pt = float(page.rect.height)

            if page_index == 0:
                section = created.Sections(1)
            else:
                created.Words.Last.InsertBreak(7)
                section = created.Sections(created.Sections.Count)

            setup = section.PageSetup
            setup.PageWidth = width_pt
            setup.PageHeight = height_pt
            setup.LeftMargin = 0
            setup.RightMargin = 0
            setup.TopMargin = 0
            setup.BottomMargin = 0
            setup.HeaderDistance = 0
            setup.FooterDistance = 0

            image_path = _extract_page_design_image(
                doc,
                page,
                work_dir / f"page_{page_index + 1}_design",
            )

            seg = segment_design_images(image_path, work_dir, width_pt, height_pt)
            design_file = seg["masked_design"] if seg["images"] else image_path

            _add_picture(
                created,
                design_file,
                0,
                0,
                width_pt,
                height_pt,
                f"Page{page_index + 1}Design",
                wrap_type=5,
                z=5,
            )
            stats["pictures"] += 1

            for img_i, img in enumerate(seg["images"], start=1):
                _add_picture(
                    created,
                    Path(img["path"]),
                    img["left"],
                    img["top"],
                    img["width"],
                    img["height"],
                    f"Page{page_index + 1}Photo{img_i}",
                    wrap_type=3,
                    z=4,
                )
                stats["pictures"] += 1

            for emb_i, emb in enumerate(extract_embedded_images(doc, page, work_dir), start=1):
                _add_picture(
                    created,
                    Path(emb["path"]),
                    emb["left"],
                    emb["top"],
                    emb["width"],
                    emb["height"],
                    f"Page{page_index + 1}Embed{emb_i}",
                    wrap_type=3,
                    z=4,
                )
                stats["pictures"] += 1

            for idx, span in enumerate(_iter_text_spans(page), start=1):
                text = normalize_text(span["text"])
                x0, y0, x1, y1 = span["bbox"]
                box_w = max(8.0, (x1 - x0) * 1.18 + 2.0)
                box_h = max(span["size"] * 1.25, (y1 - y0) + 1.0)
                textbox = created.Shapes.AddTextbox(
                    1,
                    x0,
                    y0 - max(0.0, (box_h - (y1 - y0)) * 0.25),
                    box_w,
                    box_h,
                )
                textbox.Fill.Visible = 0
                textbox.Line.Visible = 0
                textbox.WrapFormat.Type = 3
                textbox.ZOrder(0)
                textbox.Name = f"Page{page_index + 1}Text{idx}"

                frame = textbox.TextFrame
                frame.MarginLeft = 0
                frame.MarginRight = 0
                frame.MarginTop = 0
                frame.MarginBottom = 0
                frame.WordWrap = True
                frame.AutoSize = 0

                rng = frame.TextRange
                font_name = resolve_font(text, span.get("font"))
                bold = is_bold_font(span.get("font"))

                if is_formula(text):
                    ok = insert_word_equation(rng, text)
                    if ok:
                        stats["equations"] += 1
                    else:
                        rng.Text = text
                    try:
                        rng.Font.Name = "Cambria Math"
                        rng.Font.Size = span["size"]
                    except Exception:
                        pass
                else:
                    rng.Text = text
                    font = rng.Font
                    font.Name = font_name
                    font.Size = span["size"]
                    font.Bold = -1 if bold else 0
                    try:
                        font.Color = _rgb_int_to_word_bgr(span["color"])
                    except Exception:
                        pass
                    _apply_text_direction(rng, text)
                    if reading_order(text) == "rtl":
                        stats["fa_spans"] += 1
                    else:
                        stats["en_spans"] += 1

                rng.ParagraphFormat.SpaceAfter = 0
                rng.ParagraphFormat.SpaceBefore = 0
                rng.ParagraphFormat.LineSpacingRule = 0
                stats["textboxes"] += 1

        if docx_path.exists():
            docx_path.unlink()
        created.SaveAs2(str(docx_path), FileFormat=16)
        created.Close(False)
        created = None
        return stats
    finally:
        if created is not None:
            try:
                created.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        doc.close()
