"""科目餘額表工作表"""

from openpyxl import Workbook

from ..models import AccountBalance
from ..config import (
    OUTPUT_SHEET_TRIAL_BALANCE, OUTPUT_SHEET_INDEX, CATEGORIES,
)
from .excel_styles import (
    FONT_TITLE, FONT_DATA, FONT_DEBIT, FONT_CREDIT,
    FONT_SUBTOTAL, FONT_CATEGORY, FONT_LINK,
    FILL_CATEGORY, FILL_SUBTOTAL, FILL_TOTAL,
    ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT, THIN_BORDER, NUM_FMT_AMOUNT,
    apply_header_style, write_title, auto_fit_columns,
)


def write_trial_balance_sheet(
    wb: Workbook,
    balances: list[AccountBalance],
    company_name: str,
    period_info: str,
):
    """寫入科目餘額表"""
    ws = wb.create_sheet(title=OUTPUT_SHEET_TRIAL_BALANCE)

    # === 標題區 ===
    write_title(ws, 1, 1, f"{company_name} — 科目餘額表")
    write_title(ws, 2, 1, f"期間：{period_info}", FONT_DATA)

    # === 欄位標題（第 3 列）===
    headers = ['No.', '科目代碼', '科目名稱', '類別',
               '期初餘額', '借方筆數', '本期借方合計',
               '貸方筆數', '本期貸方合計', '期末餘額']
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=3, column=col_idx, value=h)
    apply_header_style(ws, 3, len(headers))

    MAX_COL = len(headers)

    # === 資料列 ===
    row = 4
    seq = 1
    grand = {'opening': 0, 'debit': 0, 'credit': 0, 'closing': 0}

    # 依類別分組
    by_category: dict[str, list[AccountBalance]] = {}
    for b in balances:
        by_category.setdefault(b.category, []).append(b)

    for cat in CATEGORIES:
        if cat not in by_category:
            continue

        # 類別標題列
        ws.cell(row=row, column=3, value=f"【{cat}】").font = FONT_CATEGORY
        for c in range(1, MAX_COL + 1):
            ws.cell(row=row, column=c).fill = FILL_CATEGORY
            ws.cell(row=row, column=c).border = THIN_BORDER
        row += 1

        cat_totals = {'opening': 0, 'debit': 0, 'credit': 0, 'closing': 0}

        for b in by_category[cat]:
            ws.cell(row=row, column=1, value=seq).alignment = ALIGN_CENTER
            ws.cell(row=row, column=2, value=b.code).alignment = ALIGN_CENTER
            ws.cell(row=row, column=3, value=b.name).alignment = ALIGN_LEFT
            ws.cell(row=row, column=4, value=b.category).alignment = ALIGN_CENTER

            _set_num(ws, row, 5, b.opening_balance)
            ws.cell(row=row, column=6, value=b.debit_count).alignment = ALIGN_CENTER
            _set_num(ws, row, 7, b.debit_total, is_debit=True)
            ws.cell(row=row, column=8, value=b.credit_count).alignment = ALIGN_CENTER
            _set_num(ws, row, 9, b.credit_total, is_credit=True)
            _set_num(ws, row, 10, b.closing_balance)

            for c in range(1, MAX_COL + 1):
                ws.cell(row=row, column=c).border = THIN_BORDER
                if ws.cell(row=row, column=c).font == FONT_DATA or not ws.cell(row=row, column=c).font.bold:
                    pass  # keep existing font

            cat_totals['opening'] += b.opening_balance
            cat_totals['debit'] += b.debit_total
            cat_totals['credit'] += b.credit_total
            cat_totals['closing'] += b.closing_balance

            seq += 1
            row += 1

        # 類別小計
        ws.cell(row=row, column=3, value=f"{cat}小計").font = FONT_SUBTOTAL
        _set_num(ws, row, 5, cat_totals['opening'])
        _set_num(ws, row, 7, cat_totals['debit'])
        _set_num(ws, row, 9, cat_totals['credit'])
        _set_num(ws, row, 10, cat_totals['closing'])
        for c in range(1, MAX_COL + 1):
            ws.cell(row=row, column=c).fill = FILL_SUBTOTAL
            ws.cell(row=row, column=c).border = THIN_BORDER
            ws.cell(row=row, column=c).font = FONT_SUBTOTAL
        row += 1

        grand['opening'] += cat_totals['opening']
        grand['debit'] += cat_totals['debit']
        grand['credit'] += cat_totals['credit']
        grand['closing'] += cat_totals['closing']

    # === 總計列 ===
    ws.cell(row=row, column=3, value="合計").font = FONT_SUBTOTAL
    _set_num(ws, row, 5, grand['opening'])
    _set_num(ws, row, 7, grand['debit'])
    _set_num(ws, row, 9, grand['credit'])
    _set_num(ws, row, 10, grand['closing'])
    for c in range(1, MAX_COL + 1):
        ws.cell(row=row, column=c).fill = FILL_TOTAL
        ws.cell(row=row, column=c).border = THIN_BORDER
        ws.cell(row=row, column=c).font = FONT_SUBTOTAL
    row += 1

    # === 驗證列 ===
    ws.cell(row=row, column=3,
            value=f"驗證：借方合計 - 貸方合計 = {grand['debit'] - grand['credit']:,.0f}"
            ).font = FONT_DATA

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


def _set_num(ws, row, col, value, is_debit=False, is_credit=False):
    cell = ws.cell(row=row, column=col, value=value)
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT
    if is_debit:
        cell.font = FONT_DEBIT
    elif is_credit:
        cell.font = FONT_CREDIT
