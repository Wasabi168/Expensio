from __future__ import annotations

import base64
import io
from typing import Any

import fitz
from PIL import Image


PAGE_WIDTH = 612.0
PAGE_HEIGHT = 792.0
MARGIN = 72.0
INDEX_FONT_SIZE = 24
BADGE_HEIGHT = 44.0
TARGET_DPI = 200
JPEG_QUALITY = 95


def _decode_image(image_data: str) -> bytes:
    if "," in image_data:
        image_data = image_data.split(",", 1)[1]
    return base64.b64decode(image_data)


def _pts_to_px(points: float) -> int:
    return max(1, int(points * TARGET_DPI / 72))


def _prepare_image(image_bytes: bytes, max_width_pts: float, max_height_pts: float) -> bytes:
    """Prepare image at sufficient pixel density for sharp PDF rendering."""
    try:
        img = Image.open(io.BytesIO(image_bytes))
    except Exception as exc:
        raise ValueError(f"無法讀取圖片格式，請改用 JPG 或 PNG：{exc}") from exc

    max_px_w = _pts_to_px(max_width_pts)
    max_px_h = _pts_to_px(max_height_pts)

    with img:
        img = img.convert("RGB")
        width, height = img.size

        # Only shrink if larger than needed; never upscale small images
        scale = min(max_px_w / width, max_px_h / height, 1.0)
        if scale < 1.0:
            new_size = (max(1, int(width * scale)), max(1, int(height * scale)))
            img = img.resize(new_size, Image.Resampling.LANCZOS)

        output = io.BytesIO()
        img.save(output, format="JPEG", quality=JPEG_QUALITY, optimize=True)
        return output.getvalue()


def _draw_index_badge(page: fitz.Page, index: int, x: float, y: float) -> float:
    badge_rect = fitz.Rect(x, y, x + 52, y + BADGE_HEIGHT)
    page.draw_rect(badge_rect, color=(0.85, 0.85, 0.85), fill=(0.95, 0.95, 0.95), width=0.5)
    page.insert_textbox(
        badge_rect,
        str(index),
        fontsize=INDEX_FONT_SIZE,
        fontname="helv",
        color=(0, 0, 0),
        align=fitz.TEXT_ALIGN_CENTER,
    )
    return BADGE_HEIGHT + 10.0


def generate_expense_document(expenses: list[dict[str, Any]]) -> bytes:
    if not expenses:
        raise ValueError("至少需要一筆憑證圖片")

    image_width_pts = PAGE_WIDTH - 2 * MARGIN
    image_top = MARGIN + BADGE_HEIGHT + 10.0
    image_height_pts = PAGE_HEIGHT - MARGIN - image_top

    doc = fitz.open()
    try:
        for expense_index, expense in enumerate(expenses, start=1):
            page = doc.new_page(width=PAGE_WIDTH, height=PAGE_HEIGHT)
            _draw_index_badge(page, expense_index, MARGIN, MARGIN)

            image_area = fitz.Rect(
                MARGIN,
                image_top,
                MARGIN + image_width_pts,
                image_top + image_height_pts,
            )

            image_bytes = _decode_image(expense["image"])
            prepared = _prepare_image(image_bytes, image_width_pts, image_height_pts)
            page.insert_image(image_area, stream=prepared, keep_proportion=True)

        buffer = io.BytesIO()
        doc.save(buffer, garbage=4, deflate=True)
        buffer.seek(0)
        return buffer.getvalue()
    finally:
        doc.close()
