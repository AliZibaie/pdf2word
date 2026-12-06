from __future__ import annotations

from pathlib import Path
from typing import Any

import pymupdf


def extract_embedded_images(doc: pymupdf.Document, page: pymupdf.Page, work_dir: Path) -> list[dict[str, Any]]:
    """Extract non-trivial embedded images with page coordinates."""
    work_dir.mkdir(parents=True, exist_ok=True)
    page_area = abs(page.rect.get_area()) or 1.0
    results: list[dict[str, Any]] = []

    infos = page.get_image_info(xrefs=True)
    for idx, info in enumerate(infos):
        xref = info.get("xref")
        if not xref:
            continue
        bbox = pymupdf.Rect(info["bbox"])
        area_ratio = abs(bbox.get_area()) / page_area
        # Skip tiny icons and keep medium/large content images.
        # Full-page design is handled separately.
        if area_ratio < 0.01 or area_ratio >= 0.85:
            continue
        try:
            extract = doc.extract_image(xref)
        except Exception:
            continue
        ext = extract.get("ext", "png")
        out = work_dir / f"embed_{page.number + 1}_{idx}.{ext}"
        out.write_bytes(extract["image"])
        results.append(
            {
                "path": out,
                "left": float(bbox.x0),
                "top": float(bbox.y0),
                "width": float(bbox.width),
                "height": float(bbox.height),
                "kind": "embedded",
            }
        )
    return results


def segment_design_images(
    design_path: Path,
    work_dir: Path,
    page_width: float,
    page_height: float,
) -> dict[str, Any]:
    """
    Traditional CV segmentation:
    - detect circular profile photos
    - detect rectangular photo-like regions via contours + texture heuristics
    Returns masked design path + list of separated image regions.
    """
    import cv2
    import numpy as np
    from PIL import Image, ImageDraw

    work_dir.mkdir(parents=True, exist_ok=True)
    design = Image.open(design_path).convert("RGB")
    arr = np.array(design)
    h, w = arr.shape[:2]
    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    gray_blur = cv2.GaussianBlur(gray, (5, 5), 0)

    separated: list[dict[str, Any]] = []
    mask_overlay = Image.new("L", design.size, 0)
    mask_draw = ImageDraw.Draw(mask_overlay)
    masked = design.copy()
    mdraw = ImageDraw.Draw(masked)

    # 1) Circular photo detection
    circles = cv2.HoughCircles(
        cv2.medianBlur(gray, 5),
        cv2.HOUGH_GRADIENT,
        dp=1.2,
        minDist=int(min(w, h) * 0.2),
        param1=120,
        param2=40,
        minRadius=int(min(w, h) * 0.035),
        maxRadius=int(min(w, h) * 0.18),
    )
    used_boxes: list[tuple[int, int, int, int]] = []

    def overlaps(a: tuple[int, int, int, int], b: tuple[int, int, int, int], iou_thr: float = 0.2) -> bool:
        ax0, ay0, ax1, ay1 = a
        bx0, by0, bx1, by1 = b
        ix0, iy0 = max(ax0, bx0), max(ay0, by0)
        ix1, iy1 = min(ax1, bx1), min(ay1, by1)
        iw, ih = max(0, ix1 - ix0), max(0, iy1 - iy0)
        inter = iw * ih
        if inter <= 0:
            return False
        area_a = max(1, (ax1 - ax0) * (ay1 - ay0))
        area_b = max(1, (bx1 - bx0) * (by1 - by0))
        return inter / float(area_a + area_b - inter) >= iou_thr

    if circles is not None:
        for c_i, c in enumerate(circles[0]):
            x, y, r = [float(v) for v in c]
            # Keep circular photos in the upper band only (resume/profile photos).
            if y > h * 0.38:
                continue
            left = max(0, int(x - r))
            top = max(0, int(y - r))
            right = min(w, int(x + r))
            bottom = min(h, int(y + r))
            box = (left, top, right, bottom)
            if any(overlaps(box, ub) for ub in used_boxes):
                continue
            used_boxes.append(box)

            crop = design.crop(box).convert("RGBA")
            alpha = Image.new("L", crop.size, 0)
            ImageDraw.Draw(alpha).ellipse((0, 0, crop.size[0] - 1, crop.size[1] - 1), fill=255)
            crop.putalpha(alpha)
            out = work_dir / f"{design_path.stem}_circle_{c_i}.png"
            crop.save(out)

            sample_x = min(w - 1, max(0, int(x + r + 8)))
            sample_y = min(h - 1, max(0, int(y)))
            fill = design.getpixel((sample_x, sample_y))
            mdraw.ellipse(box, fill=fill)
            mask_draw.ellipse(box, fill=255)

            scale_x = page_width / w
            scale_y = page_height / h
            separated.append(
                {
                    "path": out,
                    "left": left * scale_x,
                    "top": top * scale_y,
                    "width": (right - left) * scale_x,
                    "height": (bottom - top) * scale_y,
                    "kind": "circle_photo",
                }
            )

    # 2) Rectangular photo-like regions via edges + contours + texture score
    edges = cv2.Canny(gray_blur, 60, 160)
    edges = cv2.dilate(edges, np.ones((3, 3), np.uint8), iterations=1)
    contours, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    page_area = float(w * h)
    for i, cnt in enumerate(contours):
        x, y, bw, bh = cv2.boundingRect(cnt)
        area = bw * bh
        if area < page_area * 0.012 or area > page_area * 0.45:
            continue
        aspect = bw / max(1, bh)
        if aspect < 0.45 or aspect > 2.8:
            continue

        box = (x, y, x + bw, y + bh)
        if any(overlaps(box, ub, iou_thr=0.25) for ub in used_boxes):
            continue

        roi = gray[y : y + bh, x : x + bw]
        if roi.size == 0:
            continue
        # Texture heuristic: photos have higher local variance than flat UI panels.
        variance = float(np.var(roi))
        if variance < 350:
            continue
        # Reject near-solid panels / pure text blocks with very sparse edges.
        edge_density = float(np.mean(edges[y : y + bh, x : x + bw] > 0))
        if edge_density < 0.02 or edge_density > 0.45:
            continue

        used_boxes.append(box)
        crop = design.crop(box)
        out = work_dir / f"{design_path.stem}_rect_{i}.png"
        crop.save(out)

        # Fill with median border color.
        border = np.concatenate(
            [
                arr[y : y + 2, x : x + bw].reshape(-1, 3),
                arr[y + bh - 2 : y + bh, x : x + bw].reshape(-1, 3),
                arr[y : y + bh, x : x + 2].reshape(-1, 3),
                arr[y : y + bh, x + bw - 2 : x + bw].reshape(-1, 3),
            ],
            axis=0,
        )
        fill = tuple(int(v) for v in np.median(border, axis=0))
        mdraw.rectangle(box, fill=fill)
        mask_draw.rectangle(box, fill=255)

        scale_x = page_width / w
        scale_y = page_height / h
        separated.append(
            {
                "path": out,
                "left": x * scale_x,
                "top": y * scale_y,
                "width": bw * scale_x,
                "height": bh * scale_y,
                "kind": "rect_photo",
            }
        )

    masked_path = design_path.with_name(design_path.stem + "_masked" + design_path.suffix)
    masked.save(masked_path)
    return {"masked_design": masked_path, "images": separated}
