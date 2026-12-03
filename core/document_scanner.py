"""
Lightweight Document Scanner Engine (100% Pure Pillow + NumPy + PyMuPDF).
Designed for low RAM (~30-50MB) and zero heavy OpenCV dependencies on Render Free tier.
"""
from __future__ import annotations

import io
from pathlib import Path
from typing import Sequence

import pymupdf as fitz
import numpy as np
from PIL import Image, ImageFilter, ImageOps


MAX_SCAN_DIM = 2400
DEFAULT_CORNERS = [[0.06, 0.06], [0.94, 0.06], [0.94, 0.94], [0.06, 0.94]]


def load_image_exif_safe(image_bytes: bytes, max_dim: int = MAX_SCAN_DIM) -> Image.Image:
    """Load an image from bytes, apply EXIF orientation, convert to RGB, and cap size for low RAM."""
    img = Image.open(io.BytesIO(image_bytes))
    img = ImageOps.exif_transpose(img)
    if img.mode != "RGB":
        img = img.convert("RGB")

    w, h = img.size
    if max(w, h) > max_dim:
        scale = max_dim / float(max(w, h))
        new_w = max(1, int(round(w * scale)))
        new_h = max(1, int(round(h * scale)))
        img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    return img


def _order_corners(pts: Sequence[Sequence[float]]) -> list[list[float]]:
    """Order 4 points consistently as [Top-Left, Top-Right, Bottom-Right, Bottom-Left]."""
    arr = np.asarray(pts, dtype=np.float64).reshape(4, 2)
    s = arr.sum(axis=1)
    d = np.diff(arr, axis=1).reshape(-1)  # y - x
    tl = arr[np.argmin(s)]
    br = arr[np.argmax(s)]
    tr = arr[np.argmin(d)]
    bl = arr[np.argmax(d)]
    return [
        [float(tl[0]), float(tl[1])],
        [float(tr[0]), float(tr[1])],
        [float(br[0]), float(br[1])],
        [float(bl[0]), float(bl[1])],
    ]


def _polygon_area(pts: Sequence[Sequence[float]]) -> float:
    """Shoelace area of a 2D polygon."""
    arr = np.asarray(pts, dtype=np.float64)
    x = arr[:, 0]
    y = arr[:, 1]
    return 0.5 * float(abs(np.dot(x, np.roll(y, -1)) - np.dot(y, np.roll(x, -1))))


def detect_document_corners(image_bytes: bytes) -> list[list[float]]:
    """
    Fast, lightweight document corner detection (normalized 0..1 coordinates).
    Returns [TL, TR, BR, BL]. Gracefully falls back to a clean inset rectangle
    when paper/background contrast is low.
    """
    try:
        img = load_image_exif_safe(image_bytes, max_dim=420)
        w, h = img.size
        gray_img = img.convert("L").filter(ImageFilter.GaussianBlur(radius=2))
        arr = np.asarray(gray_img, dtype=np.float32)

        # Compare border brightness vs center brightness (white paper on darker desk)
        border_strip = np.concatenate([
            arr[: max(4, h // 15), :].ravel(),
            arr[-max(4, h // 15) :, :].ravel(),
            arr[:, : max(4, w // 15)].ravel(),
            arr[:, -max(4, w // 15) :].ravel(),
        ])
        center_crop = arr[h // 4 : (3 * h) // 4, w // 4 : (3 * w) // 4].ravel()

        border_med = float(np.median(border_strip))
        center_med = float(np.median(center_crop))

        if center_med - border_med < 18.0:
            return [list(p) for p in DEFAULT_CORNERS]

        thresh = border_med + (center_med - border_med) * 0.48
        mask_img = Image.fromarray(((arr >= thresh).astype(np.uint8) * 255), mode="L")
        # Morphological open + close to remove small desk reflections and fill dark text inside paper
        mask_img = mask_img.filter(ImageFilter.MinFilter(5)).filter(ImageFilter.MaxFilter(9))
        mask_img = mask_img.filter(ImageFilter.MinFilter(5))
        mask = np.asarray(mask_img, dtype=np.uint8) > 127

        ys, xs = np.nonzero(mask)
        if xs.size < (w * h * 0.15):
            return [list(p) for p in DEFAULT_CORNERS]

        # Extreme corners of foreground paper region
        s = xs.astype(np.float64) + ys.astype(np.float64)
        d = ys.astype(np.float64) - xs.astype(np.float64)

        tl_i = int(np.argmin(s))
        br_i = int(np.argmax(s))
        tr_i = int(np.argmin(d))
        bl_i = int(np.argmax(d))

        raw_pts = [
            [xs[tl_i] / float(w), ys[tl_i] / float(h)],
            [xs[tr_i] / float(w), ys[tr_i] / float(h)],
            [xs[br_i] / float(w), ys[br_i] / float(h)],
            [xs[bl_i] / float(w), ys[bl_i] / float(h)],
        ]
        ordered = _order_corners(raw_pts)
        area = _polygon_area(ordered)

        # Reject degenerate or full-frame false detections
        if area < 0.18 or area > 0.96:
            return [list(p) for p in DEFAULT_CORNERS]

        # Clamp safely inside [0.01, 0.99]
        return [
            [round(max(0.01, min(0.99, p[0])), 4), round(max(0.01, min(0.99, p[1])), 4)]
            for p in ordered
        ]
    except Exception:
        return [list(p) for p in DEFAULT_CORNERS]


def _find_perspective_coeffs(
    dst_pts: Sequence[Sequence[float]], src_pts: Sequence[Sequence[float]]
) -> tuple[float, ...]:
    """
    Solve the 8-parameter perspective homography mapping destination (x, y) -> source (X, Y)
    for PIL.Image.transform(..., Image.Transform.PERSPECTIVE).
    """
    matrix = []
    rhs = []
    for (x, y), (X, Y) in zip(dst_pts, src_pts):
        matrix.append([x, y, 1.0, 0.0, 0.0, 0.0, -X * x, -X * y])
        rhs.append(X)
        matrix.append([0.0, 0.0, 0.0, x, y, 1.0, -Y * x, -Y * y])
        rhs.append(Y)

    a = np.asarray(matrix, dtype=np.float64)
    b = np.asarray(rhs, dtype=np.float64)
    res = np.linalg.solve(a, b)
    return tuple(float(v) for v in res)


def warp_perspective(img: Image.Image, corners_norm: Sequence[Sequence[float]]) -> Image.Image:
    """Perspective-correct a document image given 4 normalized corners (0..1)."""
    w, h = img.size
    px_pts = [
        [max(0.0, min(float(w), float(p[0]) * w)), max(0.0, min(float(h), float(p[1]) * h))]
        for p in corners_norm
    ]
    tl, tr, br, bl = _order_corners(px_pts)

    width_top = float(np.hypot(tr[0] - tl[0], tr[1] - tl[1]))
    width_bot = float(np.hypot(br[0] - bl[0], br[1] - bl[1]))
    height_left = float(np.hypot(bl[0] - tl[0], bl[1] - tl[1]))
    height_right = float(np.hypot(br[0] - tr[0], br[1] - tr[1]))

    out_w = int(round(max(width_top, width_bot)))
    out_h = int(round(max(height_left, height_right)))

    if out_w < 50 or out_h < 50:
        return img

    # Cap output dimensions for Render Free RAM safety
    if max(out_w, out_h) > MAX_SCAN_DIM:
        scale = MAX_SCAN_DIM / float(max(out_w, out_h))
        out_w = max(50, int(round(out_w * scale)))
        out_h = max(50, int(round(out_h * scale)))

    dst_pts = [(0.0, 0.0), (float(out_w), 0.0), (float(out_w), float(out_h)), (0.0, float(out_h))]
    src_pts = [tuple(tl), tuple(tr), tuple(br), tuple(bl)]
    coeffs = _find_perspective_coeffs(dst_pts, src_pts)

    return img.transform(
        (out_w, out_h),
        Image.Transform.PERSPECTIVE,
        coeffs,
        resample=Image.Resampling.BICUBIC,
    )


def _estimate_illumination(img: Image.Image) -> np.ndarray:
    """
    Fast morphological background estimation (shadow removal) using downscaled MaxFilter + Blur.
    Runs in ~20-40ms with minimal memory.
    """
    w, h = img.size
    small_w = max(64, w // 8)
    small_h = max(64, h // 8)
    small = img.resize((small_w, small_h), Image.Resampling.BILINEAR)
    # Dilate bright paper background over dark text strokes, then smooth shadows
    bg_small = small.filter(ImageFilter.MaxFilter(7)).filter(ImageFilter.GaussianBlur(radius=5))
    bg = bg_small.resize((w, h), Image.Resampling.BILINEAR)
    return np.asarray(bg, dtype=np.float32)


def enhance_scan(img: Image.Image, mode: str = "magic") -> Image.Image:
    """
    Apply document scanner enhancement filter:
    - 'original': perspective-corrected original colors
    - 'magic': shadow-removed white paper with crisp preserved color ink/graphs
    - 'bw': crisp high-contrast black-and-white scan (anti-aliased for math readability)
    - 'gray': clean shadow-removed grayscale
    """
    mode = (mode or "magic").lower().strip()
    if mode == "original":
        return img

    if mode == "magic":
        arr = np.asarray(img, dtype=np.float32)
        bg = _estimate_illumination(img)
        norm = np.clip((arr / np.maximum(bg, 10.0)) * 255.0, 0.0, 255.0)
        # Push near-white paper cleanly to 255 and deepen text ink slightly
        norm = np.clip((norm - 18.0) * (255.0 / 220.0), 0.0, 255.0)
        out = Image.fromarray(norm.astype(np.uint8), mode="RGB")
        return out.filter(ImageFilter.UnsharpMask(radius=1.2, percent=115, threshold=4))

    if mode == "gray":
        gray = img.convert("L")
        arr = np.asarray(gray, dtype=np.float32)
        bg = _estimate_illumination(gray)
        norm = np.clip((arr / np.maximum(bg, 10.0)) * 255.0, 0.0, 255.0)
        norm = np.clip((norm - 20.0) * (255.0 / 215.0), 0.0, 255.0)
        out = Image.fromarray(norm.astype(np.uint8), mode="L").filter(
            ImageFilter.UnsharpMask(radius=1.2, percent=120, threshold=4)
        )
        return out.convert("RGB")

    if mode == "bw":
        gray = img.convert("L")
        arr = np.asarray(gray, dtype=np.float32)
        bg = _estimate_illumination(gray)
        norm = np.clip((arr / np.maximum(bg, 10.0)) * 255.0, 0.0, 255.0)
        # Soft-sharp adaptive binarize: pure white paper, deep black ink, readable math subscripts
        bw = np.clip((norm - 178.0) * 5.2 + 128.0, 0.0, 255.0)
        return Image.fromarray(bw.astype(np.uint8), mode="L").convert("RGB")

    return img


def process_scan(
    image_bytes: bytes,
    corners: Sequence[Sequence[float]] | None = None,
    mode: str = "magic",
    rotation: int = 0,
    jpeg_quality: int = 90,
) -> tuple[bytes, int, int]:
    """
    Full scan pipeline: EXIF orientation -> 4-corner perspective warp -> rotation -> filter.
    Returns (jpeg_bytes, width, height).
    """
    img = load_image_exif_safe(image_bytes, max_dim=MAX_SCAN_DIM)

    if corners and len(corners) == 4:
        img = warp_perspective(img, corners)

    rot = int(rotation) % 360
    if rot in (90, 180, 270):
        # PIL rotate is counter-clockwise; negate for clockwise user expectation
        img = img.rotate(-rot, expand=True)

    img = enhance_scan(img, mode=mode)

    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=jpeg_quality, optimize=True)
    return buf.getvalue(), img.width, img.height


def build_pdf_from_images(image_paths: Sequence[Path], jpeg_quality: int = 88) -> bytes:
    """
    Combine scanned images into a lightweight, crisp A4 PDF using PyMuPDF.
    Auto-matches portrait/landscape A4 orientation per page.
    """
    doc = fitz.open()
    try:
        for path in image_paths:
            if not path.exists():
                continue
            img = load_image_exif_safe(path.read_bytes(), max_dim=2200)
            w, h = img.size

            # Re-encode cleanly to JPEG in memory to keep PDF lightweight for Zalo/Messenger
            img_buf = io.BytesIO()
            img.save(img_buf, format="JPEG", quality=jpeg_quality, optimize=True)
            img_stream = img_buf.getvalue()

            # A4 dimensions in points (72 dpi): 595 x 842
            if w > h * 1.15:
                page_w, page_h = 842.0, 595.0
            else:
                page_w, page_h = 595.0, 842.0

            page = doc.new_page(width=page_w, height=page_h)
            margin = 14.0
            avail_w = page_w - 2 * margin
            avail_h = page_h - 2 * margin

            scale = min(avail_w / float(w), avail_h / float(h))
            draw_w = w * scale
            draw_h = h * scale
            x0 = (page_w - draw_w) / 2.0
            y0 = (page_h - draw_h) / 2.0

            rect = fitz.Rect(x0, y0, x0 + draw_w, y0 + draw_h)
            page.insert_image(rect, stream=img_stream)

        if len(doc) == 0:
            raise ValueError("Không có ảnh hợp lệ để tạo PDF!")

        return doc.tobytes(deflate=True, garbage=3)
    finally:
        doc.close()
