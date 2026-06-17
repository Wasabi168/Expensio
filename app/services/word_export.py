from __future__ import annotations

import io
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from PIL import Image

from app.services.pdf_export import _decode_image

INDEX_FONT_SIZE = Pt(24)
BADGE_RESERVED_HEIGHT = Inches(0.55)
JPEG_QUALITY = 95


def _content_area_inches(section) -> tuple[float, float]:
    page_width = section.page_width.inches
    page_height = section.page_height.inches
    content_width = page_width - section.left_margin.inches - section.right_margin.inches
    content_height = page_height - section.top_margin.inches - section.bottom_margin.inches
    return content_width, content_height


def _prepare_image_stream(
    image_bytes: bytes,
    max_width_in: float,
    max_height_in: float,
) -> tuple[io.BytesIO, Inches]:
    try:
        img = Image.open(io.BytesIO(image_bytes))
    except Exception as exc:
        raise ValueError(f"無法讀取圖片格式，請改用 JPG 或 PNG：{exc}") from exc

    with img:
        img = img.convert("RGB")
        width, height = img.size
        width_in = width / 96
        height_in = height / 96
        scale = min(max_width_in / width_in, max_height_in / height_in, 1.0)

        if scale < 1.0:
            new_size = (max(1, int(width * scale)), max(1, int(height * scale)))
            img = img.resize(new_size, Image.Resampling.LANCZOS)
            width_in *= scale
            height_in *= scale

        output = io.BytesIO()
        img.save(output, format="JPEG", quality=JPEG_QUALITY, optimize=True)
        output.seek(0)
        return output, Inches(width_in)


def _add_expense_entry(
    doc: Document,
    expense_index: int,
    expense: dict[str, Any],
    max_image_width_in: float,
    max_image_height_in: float,
) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph_format = paragraph.paragraph_format
    if expense_index > 1:
        paragraph_format.page_break_before = True
    paragraph_format.keep_together = True

    index_run = paragraph.add_run(str(expense_index))
    index_run.bold = True
    index_run.font.size = INDEX_FONT_SIZE
    index_run.add_break()

    image_bytes = _decode_image(expense["image"])
    image_stream, display_width = _prepare_image_stream(
        image_bytes,
        max_width_in=max_image_width_in,
        max_height_in=max_image_height_in,
    )
    picture_run = paragraph.add_run()
    picture_run.add_picture(image_stream, width=display_width)


def generate_expense_word_document(expenses: list[dict[str, Any]]) -> bytes:
    if not expenses:
        raise ValueError("至少需要一筆憑證圖片")

    doc = Document()
    section = doc.sections[0]
    content_width, content_height = _content_area_inches(section)
    max_image_width_in = content_width
    max_image_height_in = max(content_height - BADGE_RESERVED_HEIGHT.inches, 1.0)

    for expense_index, expense in enumerate(expenses, start=1):
        _add_expense_entry(
            doc,
            expense_index,
            expense,
            max_image_width_in=max_image_width_in,
            max_image_height_in=max_image_height_in,
        )

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
