from __future__ import annotations

import os
from datetime import datetime
from typing import Any

import logging

from fastapi import FastAPI, HTTPException, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

logger = logging.getLogger(__name__)

from app.services.excel_export import build_report_filename, generate_expense_report
from app.services.pdf_export import generate_expense_document
from app.services.word_export import generate_expense_word_document

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATIC_DIR = os.path.join(BASE_DIR, "static")

app = FastAPI(title="Expensio", version="1.0.0")


@app.exception_handler(RequestValidationError)
async def validation_exception_handler(_request: Request, exc: RequestValidationError) -> JSONResponse:
    messages = []
    for error in exc.errors():
        loc = " → ".join(str(part) for part in error.get("loc", []) if part != "body")
        messages.append(f"{loc}: {error.get('msg', '格式錯誤')}" if loc else error.get("msg", "格式錯誤"))
    return JSONResponse(status_code=422, content={"detail": "；".join(messages) or "請求格式錯誤"})


@app.exception_handler(Exception)
async def unhandled_exception_handler(_request: Request, exc: Exception) -> JSONResponse:
    if isinstance(exc, HTTPException):
        detail = exc.detail
        if not isinstance(detail, str):
            detail = str(detail)
        return JSONResponse(status_code=exc.status_code, content={"detail": detail})

    logger.exception("Unhandled server error")
    return JSONResponse(status_code=500, content={"detail": f"伺服器錯誤：{exc}"})


@app.get("/api/health")
async def health() -> dict[str, str]:
    return {"status": "ok"}


class ExpenseItem(BaseModel):
    date: str
    content: str = ""
    invoice_number: str = "NA"
    category: str = "Meal"
    amount: float | str
    amount_currency: str = "NTD"
    image: str = Field(default="", description="Base64 data URL or raw base64 image")


class ExportRequest(BaseModel):
    employee_name: str = ""
    expenses: list[ExpenseItem]


def _parse_report_date(expenses: list[ExpenseItem]) -> datetime:
    return datetime.strptime(expenses[0].date[:10], "%Y-%m-%d")


def _expense_payload(expenses: list[ExpenseItem]) -> list[dict[str, Any]]:
    return [item.model_dump() for item in expenses]


@app.get("/")
async def index() -> FileResponse:
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))


@app.post("/api/export/excel")
async def export_excel(request: ExportRequest) -> Response:
    if not request.expenses:
        raise HTTPException(status_code=400, detail="至少需要一筆費用")

    try:
        content = generate_expense_report(
            _expense_payload(request.expenses),
            employee_name=request.employee_name,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        logger.exception("Excel export failed")
        raise HTTPException(status_code=500, detail=f"Excel 匯出失敗：{exc}") from exc

    report_date = _parse_report_date(request.expenses)
    filename = build_report_filename(report_date.date(), request.employee_name, "xlsx")
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _validate_pdf_expenses(expenses: list[ExpenseItem]) -> bytes:
    if not expenses:
        raise HTTPException(status_code=400, detail="至少需要一筆費用")

    missing_images = [idx + 1 for idx, item in enumerate(expenses) if not item.image]
    if missing_images:
        raise HTTPException(
            status_code=400,
            detail=f"第 {', '.join(map(str, missing_images))} 筆缺少憑證圖片",
        )

    try:
        return generate_expense_document(_expense_payload(expenses))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        logger.exception("PDF generation failed")
        raise HTTPException(status_code=500, detail=f"PDF 產生失敗：{exc}") from exc


@app.post("/api/preview/pdf")
async def preview_pdf(request: ExportRequest) -> Response:
    content = _validate_pdf_expenses(request.expenses)
    report_date = _parse_report_date(request.expenses)
    filename = build_report_filename(report_date.date(), request.employee_name, "pdf")
    return Response(
        content=content,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="{filename}"'},
    )


@app.post("/api/export/pdf")
async def export_pdf(request: ExportRequest) -> Response:
    content = _validate_pdf_expenses(request.expenses)
    report_date = _parse_report_date(request.expenses)
    filename = build_report_filename(report_date.date(), request.employee_name, "pdf")
    return Response(
        content=content,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/export/word")
async def export_word(request: ExportRequest) -> Response:
    if not request.expenses:
        raise HTTPException(status_code=400, detail="至少需要一筆費用")

    missing_images = [idx + 1 for idx, item in enumerate(request.expenses) if not item.image]
    if missing_images:
        raise HTTPException(
            status_code=400,
            detail=f"第 {', '.join(map(str, missing_images))} 筆缺少憑證圖片",
        )

    try:
        content = generate_expense_word_document(_expense_payload(request.expenses))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        logger.exception("Word export failed")
        raise HTTPException(status_code=500, detail=f"Word 匯出失敗：{exc}") from exc

    report_date = _parse_report_date(request.expenses)
    filename = build_report_filename(report_date.date(), request.employee_name, "docx")
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
