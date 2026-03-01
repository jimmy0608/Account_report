"""合併分類帳工作表 — 所有科目垂直排列"""

from openpyxl import Workbook

from ..models import AccountLedger
from ..config import OUTPUT_SHEET_LEDGER, OUTPUT_SHEET_INDEX
from ..utils.date_utils import format_roc_date
from .excel_styles import (
    FONT_TITLE, FONT_DATA, FONT_DEBIT, FONT_CREDIT,
    FONT_LINK, FONT_SUBTOTAL, FONT_CATEGORY,
    FILL_ACCOUNT_TITLE, FILL_SUBTOTAL, ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT,
    THIN_BORDER, NUM_FMT_AMOUNT,
    apply_header_style, write_title, auto_fit_columns,
)


def write_ledger_sheet(
    wb: Workbook,
    ledgers: list[AccountLedger],
    company_name: str,
    period_info: str,
) -> dict[str, int]:
    """
    寫入合併分類帳。
    回傳 {科目代碼: 該科目起始列號} 供 INDEX 超連結使用。
    """
    ws = wb.create_sheet(title=OUTPUT_SHEET_LEDGER)

    # === 標題區 ===
    write_title(ws, 1, 1, f"{company_name} — 合併分類帳（依科目排序）")
    write_title(ws, 2, 1, f"期間：{period_info}", FONT_DATA)

    HEADERS = ['日期', '傳票號碼', '摘要', '借方金額', '貸方金額', '借/貸', '餘額']
    MAX_COL = len(HEADERS)

    row = 3
    account_row_map: dict[str, int] = {}

    for lg in ledgers:
        # === 科目標題列 ===
        row += 1
        account_row_map[lg.code] = row

        # 科目標題
        title_text = f"【{lg.code}】{lg.name}"
        ws.cell(row=row, column=1, value=title_text).font = FONT_CATEGORY
        for c in range(1, MAX_COL + 1):
            ws.cell(row=row, column=c).fill = FILL_ACCOUNT_TITLE

        # 回INDEX 超連結
        link_cell = ws.cell(row=row, column=MAX_COL, value="↑ 回INDEX")
        link_cell.font = FONT_LINK
        link_cell.hyperlink = f"#'{OUTPUT_SHEET_INDEX}'!A1"
        link_cell.alignment = ALIGN_RIGHT

        # === 欄位標題 ===
        row += 1
        for col_idx, h in enumerate(HEADERS, 1):
            ws.cell(row=row, column=col_idx, value=h)
        apply_header_style(ws, row, MAX_COL)

        # === 期初餘額列 ===
        row += 1
        ws.cell(row=row, column=1, value="(期初)").alignment = ALIGN_CENTER
        ws.cell(row=row, column=1).font = FONT_DATA
        ws.cell(row=row, column=3, value="結轉金額").font = FONT_DATA
        ws.cell(row=row, column=6,
                value=lg.opening_direction).alignment = ALIGN_CENTER
        ws.cell(row=row, column=6).font = FONT_DATA
        _set_num(ws, row, 7, lg.opening_balance)
        for c in range(1, MAX_COL + 1):
            ws.cell(row=row, column=c).border = THIN_BORDER

        # === 明細列 ===
        for le in lg.entries:
            row += 1
            ws.cell(row=row, column=1,
                    value=format_roc_date(le.date) if le.date else "").alignment = ALIGN_CENTER
            ws.cell(row=row, column=1).font = FONT_DATA
            ws.cell(row=row, column=2, value=le.voucher_no).alignment = ALIGN_CENTER
            ws.cell(row=row, column=2).font = FONT_DATA
            ws.cell(row=row, column=3, value=le.summary).font = FONT_DATA
            ws.cell(row=row, column=3).alignment = ALIGN_LEFT

            if le.debit_amount > 0:
                cell = ws.cell(row=row, column=4, value=le.debit_amount)
                cell.number_format = NUM_FMT_AMOUNT
                cell.font = FONT_DEBIT
                cell.alignment = ALIGN_RIGHT
            if le.credit_amount > 0:
                cell = ws.cell(row=row, column=5, value=le.credit_amount)
                cell.number_format = NUM_FMT_AMOUNT
                cell.font = FONT_CREDIT
                cell.alignment = ALIGN_RIGHT

            ws.cell(row=row, column=6,
                    value=le.balance_direction).alignment = ALIGN_CENTER
            ws.cell(row=row, column=6).font = FONT_DATA
            _set_num(ws, row, 7, le.balance)

            for c in range(1, MAX_COL + 1):
                ws.cell(row=row, column=c).border = THIN_BORDER

        # === 小計列 ===
        row += 1
        ws.cell(row=row, column=1, value="小計").font = FONT_SUBTOTAL
        ws.cell(row=row, column=3,
                value=f"借方 {lg.debit_count} 筆  貸方 {lg.credit_count} 筆"
                ).font = FONT_SUBTOTAL
        _set_num(ws, row, 4, lg.debit_total)
        ws.cell(row=row, column=4).font = FONT_SUBTOTAL
        _set_num(ws, row, 5, lg.credit_total)
        ws.cell(row=row, column=5).font = FONT_SUBTOTAL
        _set_num(ws, row, 7, lg.closing_balance)
        ws.cell(row=row, column=7).font = FONT_SUBTOTAL

        for c in range(1, MAX_COL + 1):
            ws.cell(row=row, column=c).fill = FILL_SUBTOTAL
            ws.cell(row=row, column=c).border = THIN_BORDER

        # 科目間空白列
        row += 1

    # === 凍結 & 欄寬 ===
    ws.freeze_panes = 'A3'
    auto_fit_columns(ws)

    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    return account_row_map


def _set_num(ws, row, col, value):
    cell = ws.cell(row=row, column=col, value=value)
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT
