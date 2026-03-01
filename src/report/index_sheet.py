"""INDEX 工作表 — 科目索引（含超連結）"""

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from ..models import AccountLedger
from ..config import (
    OUTPUT_SHEET_INDEX, OUTPUT_SHEET_JOURNAL,
    OUTPUT_SHEET_LEDGER, OUTPUT_SHEET_TRIAL_BALANCE,
    OUTPUT_SHEET_BALANCE_SHEET, OUTPUT_SHEET_INCOME, OUTPUT_SHEET_ERRORS,
    DEBIT_CATEGORIES,
)
from .excel_styles import (
    FONT_TITLE, FONT_DATA, FONT_LINK, FONT_SUBTOTAL,
    FILL_HEADER, ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT,
    THIN_BORDER, NUM_FMT_AMOUNT,
    apply_header_style, write_title, auto_fit_columns,
)


def write_index_sheet(
    wb: Workbook,
    ledgers: list[AccountLedger],
    company_name: str,
    period_info: str,
    ledger_row_map: dict[str, int] | None = None,
):
    """寫入 INDEX 工作表"""
    ws = wb.create_sheet(title=OUTPUT_SHEET_INDEX)

    # === 標題區 ===
    write_title(ws, 1, 1, f"{company_name} — 會計科目索引")
    write_title(ws, 2, 1, f"期間：{period_info}", FONT_DATA)

    # === 欄位標題（第 3 列）===
    headers = ['No.', '科目代碼', '科目名稱', '期初餘額',
               '借方筆', '借方發生數', '貸方筆', '貸方發生數', '期末餘額']
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=3, column=col_idx, value=h)
    apply_header_style(ws, 3, len(headers))

    # === 資料列 ===
    row = 4
    for idx, lg in enumerate(ledgers, 1):
        ws.cell(row=row, column=1, value=idx).alignment = ALIGN_CENTER
        ws.cell(row=row, column=2, value=lg.code).alignment = ALIGN_CENTER

        # 科目名稱（含超連結到分類帳）
        name_cell = ws.cell(row=row, column=3, value=lg.name)
        name_cell.font = FONT_LINK
        name_cell.alignment = ALIGN_LEFT
        if ledger_row_map and lg.code in ledger_row_map:
            target_row = ledger_row_map[lg.code]
            name_cell.hyperlink = f"#'{OUTPUT_SHEET_LEDGER}'!A{target_row}"

        # 數字欄位
        opening_signed = _to_signed_balance(
            lg.opening_balance,
            lg.opening_direction,
            lg.category,
        )
        closing_signed = _to_signed_balance(
            lg.closing_balance,
            lg.closing_direction,
            lg.category,
        )

        _set_num(ws, row, 4, opening_signed)
        ws.cell(row=row, column=5, value=lg.debit_count).alignment = ALIGN_CENTER
        _set_num(ws, row, 6, lg.debit_total)
        ws.cell(row=row, column=7, value=lg.credit_count).alignment = ALIGN_CENTER
        _set_num(ws, row, 8, lg.credit_total)
        _set_num(ws, row, 9, closing_signed)

        # 框線
        for c in range(1, len(headers) + 1):
            ws.cell(row=row, column=c).border = THIN_BORDER
            cell_obj = ws.cell(row=row, column=c)
            if not cell_obj.font.bold and cell_obj.font.color is None:
                cell_obj.font = FONT_DATA

        row += 1

    # === 底部連結 ===
    row += 1
    links = [
        (OUTPUT_SHEET_JOURNAL, '📋 日記帳整理'),
        (OUTPUT_SHEET_TRIAL_BALANCE, '📊 科目餘額表'),
        (OUTPUT_SHEET_BALANCE_SHEET, '🏦 資產負債表'),
        (OUTPUT_SHEET_INCOME, '💰 損益表'),
        (OUTPUT_SHEET_ERRORS, '⚠️ 錯誤清單'),
    ]
    for col_idx, (sheet, label) in enumerate(links, 1):
        cell = ws.cell(row=row, column=col_idx, value=label)
        cell.font = FONT_LINK
        cell.hyperlink = f"#'{sheet}'!A1"

    # === 凍結 & 欄寬 ===
    ws.freeze_panes = 'A4'
    auto_fit_columns(ws)

    # 列印設定
    ws.sheet_properties.pageSetUpPr = None
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4


def _set_num(ws, row, col, value):
    cell = ws.cell(row=row, column=col, value=value)
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT


def _to_signed_balance(
    amount: float,
    direction: str,
    category: str,
) -> float:
    expected_direction = '借' if category in DEBIT_CATEGORIES else '貸'
    return amount if direction == expected_direction else -amount
