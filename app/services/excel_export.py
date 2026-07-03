from __future__ import annotations

import io
from datetime import date, datetime
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
CATEGORIES = [
    "Transportation",
    "office",
    "Meal",
    "exhibition",
    "postage",
    "hotel",
    "Telecommunication",
]

DATA_START_ROW = 3

THIN = Side(style="thin")
ALL_BORDERS = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GRAY_FILL = PatternFill(fill_type="solid", fgColor="D9D9D9")
HEADER_FONT = Font(name="Arial", size=10)
TITLE_FONT = Font(name="Arial", size=12, bold=True)
DATA_FONT = Font(name="Arial", size=10)
SUM_FONT = Font(name="Arial", size=10, bold=True)
CENTER = Alignment(horizontal="center", vertical="top", wrap_text=True)
LEFT_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)


def _parse_date(value: str | date | datetime) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return datetime.strptime(value[:10], "%Y-%m-%d").date()


def _month_title(report_date: date, employee_name: str) -> str:
    month_label = report_date.strftime("%B %Y")
    name = employee_name.strip()
    if name:
        return f"MONTHLY EXPENSES - {month_label} - {name}"
    return f"MONTHLY EXPENSES - {month_label}"


def generate_expense_report(
    expenses: list[dict[str, Any]],
    employee_name: str = "",
    currency_format: str = "[$NT$-404]#,##0",
) -> bytes:
    if not expenses:
        raise ValueError("至少需要一筆費用資料")

    report_date = _parse_date(expenses[0]["date"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Form"

    ws.merge_cells("A1:G1")
    title_cell = ws["A1"]
    title_cell.value = _month_title(report_date, employee_name)
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    headers = [
        "#",
        "date",
        "event",
        "invoice number",
        "category",
        "amount\n(in local currency 1)",
        "amount\n(in EUR currency 2)",
    ]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col, value=header)
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = ALL_BORDERS
        cell.fill = GRAY_FILL

    data_end_row = DATA_START_ROW + len(expenses) - 1
    sum_row = data_end_row + 1
    legend_row = sum_row + 2

    for idx, expense in enumerate(expenses):
        row = DATA_START_ROW + idx

        expense_date = _parse_date(expense["date"])
        amount = expense.get("amount")
        if isinstance(amount, str) and amount.startswith("="):
            amount_value = amount
        else:
            amount_value = float(amount)

        is_eur = expense.get("amount_currency") == "EUR"
        values = [
            f"=ROW()-2",
            expense_date,
            expense.get("content", ""),
            expense.get("invoice_number", "NA") or "NA",
            expense.get("category", "Meal"),
            None if is_eur else amount_value,
            amount_value if is_eur else None,
        ]
        eur_format = "[$€-407]#,##0"
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.font = DATA_FONT
            cell.border = ALL_BORDERS
            cell.alignment = CENTER if col in (1, 2, 4, 5, 6, 7) else LEFT_WRAP
            if col == 2:
                cell.number_format = "mm-dd-yy"
            if col == 6 and value is not None:
                cell.number_format = currency_format
            if col == 7 and value is not None:
                cell.number_format = eur_format

    sum_cell = ws.cell(row=sum_row, column=6, value=f"=SUM(F{DATA_START_ROW}:F{data_end_row})")
    sum_cell.font = SUM_FONT
    sum_cell.border = ALL_BORDERS
    sum_cell.fill = GRAY_FILL
    sum_cell.number_format = currency_format

    eur_sum_cell = ws.cell(row=sum_row, column=7, value=f"=SUM(G{DATA_START_ROW}:G{data_end_row})")
    eur_sum_cell.font = SUM_FONT
    eur_sum_cell.border = ALL_BORDERS
    eur_sum_cell.fill = GRAY_FILL
    eur_sum_cell.number_format = "[$€-407]#,##0"

    ws.cell(row=legend_row, column=3, value="\\")
    ws.cell(
        row=legend_row + 1,
        column=3,
        value="category: Transportation, office, Meal, exhibition, postage, hotel",
    )

    column_widths = {
        "A": 3.0,
        "B": 11.42578125,
        "C": 74.42578125,
        "D": 14.7109375,
        "E": 18.0,
        "F": 13.28515625,
        "G": 14.7109375,
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 15.75
    ws.row_dimensions[2].height = 38.25

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def _safe_filename_part(name: str) -> str:
    for char in '\\/:*?"<>|':
        name = name.replace(char, "_")
    return name.strip()


def build_report_filename(report_date: date, employee_name: str, extension: str) -> str:
    month_abbr = report_date.strftime("%b %Y")
    safe_name = _safe_filename_part(employee_name)
    if extension == "xlsx":
        base = f"{month_abbr} - Expense Report"
    else:
        base = f"{month_abbr} - Expense Document"
    if safe_name:
        return f"{base} - {safe_name}.{extension}"
    return f"{base}.{extension}"
