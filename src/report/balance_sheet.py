"""資產負債表工作表"""

from openpyxl import Workbook

from ..models import AccountBalance
from ..config import OUTPUT_SHEET_BALANCE_SHEET, OUTPUT_SHEET_INDEX
from ..processor.balance_calc import get_net_income
from .excel_styles import (
    FONT_TITLE, FONT_SUBTITLE, FONT_DATA, FONT_SUBTOTAL, FONT_LINK,
    FILL_SUBTOTAL, FILL_TOTAL,
    ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT, THIN_BORDER, NUM_FMT_AMOUNT,
    BOTTOM_BORDER,
    write_title, auto_fit_columns,
)


def write_balance_sheet(
    wb: Workbook,
    balances: list[AccountBalance],
    company_name: str,
    period_end: str,
):
    """寫入資產負債表（左右並列格式）"""
    ws = wb.create_sheet(title=OUTPUT_SHEET_BALANCE_SHEET)

    # === 標題區 ===
    write_title(ws, 1, 1, company_name)
    write_title(ws, 2, 1, "資產負債表", FONT_SUBTITLE)
    ws.cell(row=3, column=1, value=f"民國{period_end}").font = FONT_DATA
    ws.cell(row=4, column=1, value="").font = FONT_DATA
    ws.cell(row=4, column=4, value="單位：新台幣元").font = FONT_DATA
    ws.cell(row=4, column=4).alignment = ALIGN_RIGHT

    # 欄位標題
    ws.cell(row=5, column=1, value="資產項目").font = FONT_SUBTOTAL
    ws.cell(row=5, column=2, value="金額").font = FONT_SUBTOTAL
    ws.cell(row=5, column=2).alignment = ALIGN_RIGHT
    ws.cell(row=5, column=3, value="負債及權益項目").font = FONT_SUBTOTAL
    ws.cell(row=5, column=4, value="金額").font = FONT_SUBTOTAL
    ws.cell(row=5, column=4).alignment = ALIGN_RIGHT
    for c in range(1, 5):
        ws.cell(row=5, column=c).border = BOTTOM_BORDER

    # === 分類科目 ===
    assets = [b for b in balances if b.category == '資產']
    liabilities = [b for b in balances if b.category == '負債']
    equity = [b for b in balances if b.category == '權益']
    net_income = get_net_income(balances)

    # --- 左側：資產 ---
    asset_rows = []
    # 流動資產
    current_assets = [a for a in assets if not _is_fixed_asset(a.code)]
    fixed_assets = [a for a in assets if _is_fixed_asset(a.code)]

    if current_assets:
        asset_rows.append(("流動資產", None, True))
        for a in current_assets:
            asset_rows.append((f"  {a.name}", a.closing_balance, False))
        ca_total = sum(a.closing_balance for a in current_assets)
        asset_rows.append(("流動資產總額", ca_total, True))
        asset_rows.append(("", None, False))

    if fixed_assets:
        asset_rows.append(("不動產、廠房及設備", None, True))
        fa_total = 0.0
        for a in fixed_assets:
            val = a.closing_balance
            # 累計折舊以負數表達
            if '累計折舊' in a.name:
                asset_rows.append((f"  減：{a.name}", -val, False))
                fa_total -= val
            else:
                asset_rows.append((f"  {a.name}", val, False))
                fa_total += val
        asset_rows.append(("不動產總額", fa_total, True))

    asset_total = sum(a.closing_balance for a in current_assets) + sum(
        -a.closing_balance if '累計折舊' in a.name else a.closing_balance
        for a in fixed_assets
    )

    # --- 右側：負債 + 權益 ---
    liab_rows = []
    if liabilities:
        liab_rows.append(("流動負債", None, True))
        for l in liabilities:
            liab_rows.append((f"  {l.name}", l.closing_balance, False))
        liab_total = sum(l.closing_balance for l in liabilities)
        liab_rows.append(("流動負債總額", liab_total, True))
        liab_rows.append(("", None, False))
    else:
        liab_total = 0.0

    if equity or net_income:
        liab_rows.append(("權益", None, True))
        eq_total = 0.0
        for e in equity:
            liab_rows.append((f"  {e.name}", e.closing_balance, False))
            eq_total += e.closing_balance
        # 本期損益
        liab_rows.append(("  本期損益", net_income, False))
        eq_total += net_income
        liab_rows.append(("權益總額", eq_total, True))

    liab_eq_total = liab_total + sum(e.closing_balance for e in equity) + net_income

    # === 寫入資料 ===
    max_rows = max(len(asset_rows), len(liab_rows))
    start_row = 6

    for i in range(max_rows):
        r = start_row + i

        # 左側
        if i < len(asset_rows):
            label, amount, is_bold = asset_rows[i]
            cell_l = ws.cell(row=r, column=1, value=label)
            cell_l.font = FONT_SUBTOTAL if is_bold else FONT_DATA
            cell_l.alignment = ALIGN_LEFT
            if amount is not None:
                cell_a = ws.cell(row=r, column=2, value=amount)
                cell_a.number_format = NUM_FMT_AMOUNT
                cell_a.alignment = ALIGN_RIGHT
                cell_a.font = FONT_SUBTOTAL if is_bold else FONT_DATA

        # 右側
        if i < len(liab_rows):
            label, amount, is_bold = liab_rows[i]
            cell_l = ws.cell(row=r, column=3, value=label)
            cell_l.font = FONT_SUBTOTAL if is_bold else FONT_DATA
            cell_l.alignment = ALIGN_LEFT
            if amount is not None:
                cell_a = ws.cell(row=r, column=4, value=amount)
                cell_a.number_format = NUM_FMT_AMOUNT
                cell_a.alignment = ALIGN_RIGHT
                cell_a.font = FONT_SUBTOTAL if is_bold else FONT_DATA

    # === 總計列 ===
    total_row = start_row + max_rows + 1
    for c in range(1, 5):
        ws.cell(row=total_row, column=c).border = BOTTOM_BORDER

    ws.cell(row=total_row, column=1, value="資產總計").font = FONT_SUBTOTAL
    cell = ws.cell(row=total_row, column=2, value=asset_total)
    cell.number_format = NUM_FMT_AMOUNT
    cell.font = FONT_SUBTOTAL
    cell.alignment = ALIGN_RIGHT

    ws.cell(row=total_row, column=3, value="負債及權益總計").font = FONT_SUBTOTAL
    cell = ws.cell(row=total_row, column=4, value=liab_eq_total)
    cell.number_format = NUM_FMT_AMOUNT
    cell.font = FONT_SUBTOTAL
    cell.alignment = ALIGN_RIGHT

    for c in range(1, 5):
        ws.cell(row=total_row, column=c).fill = FILL_TOTAL

    # 平衡驗證
    total_row += 1
    diff = asset_total - liab_eq_total
    status = "✅ 平衡" if abs(diff) < 0.01 else f"❌ 差額 {diff:,.0f}"
    ws.cell(row=total_row, column=1, value=f"驗證：{status}").font = FONT_DATA

    # === 底部連結 ===
    total_row += 2
    cell = ws.cell(row=total_row, column=1, value="🔍 回INDEX")
    cell.font = FONT_LINK
    cell.hyperlink = f"#'{OUTPUT_SHEET_INDEX}'!A1"

    # === 欄寬 ===
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 25
    ws.column_dimensions['D'].width = 15

    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4


def _is_fixed_asset(code: str) -> bool:
    """判斷是否為不動產/設備（代碼 14xx）"""
    return code.startswith('14')
