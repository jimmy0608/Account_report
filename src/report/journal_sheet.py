"""日記帳整理工作表"""

from openpyxl import Workbook

from ..models import JournalEntry
from ..config import OUTPUT_SHEET_JOURNAL, OUTPUT_SHEET_INDEX
from ..utils.date_utils import format_roc_date
from .excel_styles import (
    FONT_TITLE, FONT_DATA, FONT_DEBIT, FONT_CREDIT, FONT_GRAY,
    FONT_LINK, FONT_SUBTOTAL,
    FILL_SUBTOTAL, FILL_ALT_ROW, ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT,
    THIN_BORDER, NUM_FMT_AMOUNT,
    apply_header_style, write_title, auto_fit_columns,
)


def write_journal_sheet(
    wb: Workbook,
    entries: list[JournalEntry],
    company_name: str,
    period_info: str,
):
    """寫入日記帳整理工作表"""
    ws = wb.create_sheet(title=OUTPUT_SHEET_JOURNAL)

    # === 標題區 ===
    write_title(ws, 1, 1, f"{company_name} — 日記帳整理")
    write_title(ws, 2, 1, f"期間：{period_info}", FONT_DATA)

    # === 欄位標題（第 3 列）===
    headers = ['原始列號', '日期', '傳票號碼', '科目代碼',
               '科目名稱', '摘要', '借方金額', '貸方金額', '原始科目']
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=3, column=col_idx, value=h)
    apply_header_style(ws, 3, len(headers))

    # === 資料列 ===
    row = 4
    voucher_idx = 0
    prev_date = None

    total_debit = 0.0
    total_credit = 0.0

    for entry in entries:
        # 傳票交替底色
        if entry.date != prev_date:
            voucher_idx += 1
            prev_date = entry.date

        ws.cell(row=row, column=1, value=entry.row_number).alignment = ALIGN_CENTER
        ws.cell(row=row, column=2,
                value=format_roc_date(entry.date) if entry.date else "").alignment = ALIGN_CENTER
        ws.cell(row=row, column=3, value=entry.voucher_no).alignment = ALIGN_CENTER
        ws.cell(row=row, column=4, value=entry.account_code).alignment = ALIGN_CENTER
        ws.cell(row=row, column=5, value=entry.account_name).alignment = ALIGN_LEFT

        ws.cell(row=row, column=6, value=entry.summary).alignment = ALIGN_LEFT

        # 借方金額
        if entry.debit_amount > 0:
            cell_d = ws.cell(row=row, column=7, value=entry.debit_amount)
            cell_d.number_format = NUM_FMT_AMOUNT
            cell_d.font = FONT_DEBIT
            cell_d.alignment = ALIGN_RIGHT
            total_debit += entry.debit_amount

        # 貸方金額
        if entry.credit_amount > 0:
            cell_c = ws.cell(row=row, column=8, value=entry.credit_amount)
            cell_c.number_format = NUM_FMT_AMOUNT
            cell_c.font = FONT_CREDIT
            cell_c.alignment = ALIGN_RIGHT
            total_credit += entry.credit_amount

        # 原始科目（灰字）
        if entry.original_account:
            ws.cell(row=row, column=9, value=entry.original_account).font = FONT_GRAY

        # 框線 + 交替底色
        for c in range(1, len(headers) + 1):
            ws.cell(row=row, column=c).border = THIN_BORDER
            cell_obj = ws.cell(row=row, column=c)
            if not cell_obj.font.bold and cell_obj.font.color is None:
                cell_obj.font = FONT_DATA
        if voucher_idx % 2 == 0:
            for c in range(1, len(headers) + 1):
                ws.cell(row=row, column=c).fill = FILL_ALT_ROW

        row += 1

    # === 合計列 ===
    ws.cell(row=row, column=6, value="合計").font = FONT_SUBTOTAL
    ws.cell(row=row, column=6).alignment = ALIGN_RIGHT

    cell_td = ws.cell(row=row, column=7, value=total_debit)
    cell_td.number_format = NUM_FMT_AMOUNT
    cell_td.font = FONT_SUBTOTAL
    cell_td.alignment = ALIGN_RIGHT

    cell_tc = ws.cell(row=row, column=8, value=total_credit)
    cell_tc.number_format = NUM_FMT_AMOUNT
    cell_tc.font = FONT_SUBTOTAL
    cell_tc.alignment = ALIGN_RIGHT

    for c in range(1, len(headers) + 1):
        ws.cell(row=row, column=c).fill = FILL_SUBTOTAL
        ws.cell(row=row, column=c).border = THIN_BORDER

    # === 底部連結 ===
    row += 2
    cell = ws.cell(row=row, column=1, value="🔍 回INDEX")
    cell.font = FONT_LINK
    cell.hyperlink = f"#'{OUTPUT_SHEET_INDEX}'!A1"

    # === 凍結 & 欄寬 ===
    ws.freeze_panes = 'A4'
    auto_fit_columns(ws)

    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
