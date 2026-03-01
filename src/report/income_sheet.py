"""損益表工作表"""

from openpyxl import Workbook

from ..models import AccountBalance
from ..config import OUTPUT_SHEET_INCOME, OUTPUT_SHEET_INDEX
from .excel_styles import (
    FONT_TITLE, FONT_SUBTITLE, FONT_DATA, FONT_SUBTOTAL, FONT_LINK,
    FILL_SUBTOTAL, FILL_TOTAL,
    ALIGN_LEFT, ALIGN_RIGHT, THIN_BORDER, NUM_FMT_AMOUNT, BOTTOM_BORDER,
    write_title, auto_fit_columns,
)


def write_income_sheet(
    wb: Workbook,
    balances: list[AccountBalance],
    company_name: str,
    period_info: str,
):
    """寫入損益表"""
    ws = wb.create_sheet(title=OUTPUT_SHEET_INCOME)

    # === 標題區 ===
    write_title(ws, 1, 1, company_name)
    write_title(ws, 2, 1, "損益表", FONT_SUBTITLE)
    ws.cell(row=3, column=1, value=f"期間：{period_info}").font = FONT_DATA
    ws.cell(row=4, column=2, value="單位：新台幣元").font = FONT_DATA
    ws.cell(row=4, column=2).alignment = ALIGN_RIGHT

    # 欄位標題
    ws.cell(row=5, column=1, value="項目").font = FONT_SUBTOTAL
    ws.cell(row=5, column=2, value="金額").font = FONT_SUBTOTAL
    ws.cell(row=5, column=2).alignment = ALIGN_RIGHT
    for c in range(1, 3):
        ws.cell(row=5, column=c).border = BOTTOM_BORDER

    # === 收入 ===
    income_items = [b for b in balances if b.category == '收入']
    expense_items = [b for b in balances if b.category == '費用']

    row = 6

    # 營業收入
    ws.cell(row=row, column=1, value="營業收入").font = FONT_SUBTOTAL
    row += 1

    income_total = 0.0
    for item in income_items:
        ws.cell(row=row, column=1, value=f"  {item.name}").font = FONT_DATA
        ws.cell(row=row, column=1).alignment = ALIGN_LEFT
        cell = ws.cell(row=row, column=2, value=item.closing_balance)
        cell.number_format = NUM_FMT_AMOUNT
        cell.alignment = ALIGN_RIGHT
        cell.font = FONT_DATA
        income_total += item.closing_balance
        row += 1

    # 收入小計
    ws.cell(row=row, column=1, value="營業收入合計").font = FONT_SUBTOTAL
    cell = ws.cell(row=row, column=2, value=income_total)
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT
    cell.font = FONT_SUBTOTAL
    for c in range(1, 3):
        ws.cell(row=row, column=c).fill = FILL_SUBTOTAL
        ws.cell(row=row, column=c).border = THIN_BORDER
    row += 2

    # === 費用 ===
    ws.cell(row=row, column=1, value="營業費用").font = FONT_SUBTOTAL
    row += 1

    expense_total = 0.0
    for item in expense_items:
        ws.cell(row=row, column=1, value=f"  {item.name}").font = FONT_DATA
        ws.cell(row=row, column=1).alignment = ALIGN_LEFT
        cell = ws.cell(row=row, column=2, value=item.closing_balance)
        cell.number_format = NUM_FMT_AMOUNT
        cell.alignment = ALIGN_RIGHT
        cell.font = FONT_DATA
        expense_total += item.closing_balance
        row += 1

    # 費用小計
    ws.cell(row=row, column=1, value="營業費用合計").font = FONT_SUBTOTAL
    cell = ws.cell(row=row, column=2, value=expense_total)
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT
    cell.font = FONT_SUBTOTAL
    for c in range(1, 3):
        ws.cell(row=row, column=c).fill = FILL_SUBTOTAL
        ws.cell(row=row, column=c).border = THIN_BORDER
    row += 2

    # === 淨利 ===
    net_income = income_total - expense_total
    label = "營業淨利" if net_income >= 0 else "營業淨損"
    ws.cell(row=row, column=1, value=label).font = FONT_SUBTOTAL
    cell = ws.cell(row=row, column=2, value=net_income)
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT
    cell.font = FONT_SUBTOTAL
    for c in range(1, 3):
        ws.cell(row=row, column=c).fill = FILL_TOTAL
        ws.cell(row=row, column=c).border = THIN_BORDER

    # === 底部連結 ===
    row += 3
    cell = ws.cell(row=row, column=1, value="🔍 回INDEX")
    cell.font = FONT_LINK
    cell.hyperlink = f"#'{OUTPUT_SHEET_INDEX}'!A1"

    # === 欄寬 ===
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 18

    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
