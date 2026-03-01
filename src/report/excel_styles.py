"""Excel 共用樣式定義"""

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers

# ============================================================
# 字體
# ============================================================
FONT_TITLE = Font(name='微軟正黑體', size=14, bold=True)
FONT_SUBTITLE = Font(name='微軟正黑體', size=12, bold=True)
FONT_HEADER = Font(name='微軟正黑體', size=11, bold=True, color='FFFFFF')
FONT_DATA = Font(name='微軟正黑體', size=10)
FONT_DEBIT = Font(name='微軟正黑體', size=10, color='1565C0')
FONT_CREDIT = Font(name='微軟正黑體', size=10, color='C62828')
FONT_LINK = Font(name='微軟正黑體', size=10, color='0563C1', underline='single')
FONT_GRAY = Font(name='微軟正黑體', size=10, color='808080')
FONT_SUBTOTAL = Font(name='微軟正黑體', size=10, bold=True)
FONT_CATEGORY = Font(name='微軟正黑體', size=11, bold=True)
FONT_ERROR_CRITICAL = Font(name='微軟正黑體', size=10, color='C62828')
FONT_ERROR_WARNING = Font(name='微軟正黑體', size=10, color='E65100')

# ============================================================
# 底色
# ============================================================
FILL_HEADER = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
FILL_SUBTOTAL = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
FILL_TOTAL = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
FILL_ERROR = PatternFill(start_color='FFE0E0', end_color='FFE0E0', fill_type='solid')
FILL_CATEGORY = PatternFill(start_color='E3F2FD', end_color='E3F2FD', fill_type='solid')
FILL_ALT_ROW = PatternFill(start_color='F9F9F9', end_color='F9F9F9', fill_type='solid')
FILL_ACCOUNT_TITLE = PatternFill(start_color='DAEEF3', end_color='DAEEF3', fill_type='solid')

# ============================================================
# 對齊
# ============================================================
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center')
ALIGN_RIGHT = Alignment(horizontal='right', vertical='center')
ALIGN_LEFT_WRAP = Alignment(horizontal='left', vertical='center', wrap_text=True)

# ============================================================
# 框線
# ============================================================
THIN_SIDE = Side(style='thin')
THIN_BORDER = Border(
    left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE,
)
BOTTOM_BORDER = Border(bottom=Side(style='medium'))

# ============================================================
# 數字格式
# ============================================================
NUM_FMT_AMOUNT = '#,##0'


# ============================================================
# 工具函數
# ============================================================

def apply_header_style(ws, row_num: int, max_col: int):
    """套用欄位標題列樣式"""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = THIN_BORDER


def apply_data_row(ws, row_num: int, max_col: int, font=None):
    """套用資料列基本樣式"""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font = font or FONT_DATA
        cell.border = THIN_BORDER


def apply_subtotal_row(ws, row_num: int, max_col: int):
    """套用小計列樣式"""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font = FONT_SUBTOTAL
        cell.fill = FILL_SUBTOTAL
        cell.border = THIN_BORDER


def apply_total_row(ws, row_num: int, max_col: int):
    """套用總計列樣式"""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font = FONT_SUBTOTAL
        cell.fill = FILL_TOTAL
        cell.border = THIN_BORDER


def write_title(ws, row: int, col: int, text: str, font=None):
    """寫入標題文字"""
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = font or FONT_TITLE
    return cell


def set_amount_format(cell, is_debit: bool = False, is_credit: bool = False):
    """設定金額儲存格格式"""
    cell.number_format = NUM_FMT_AMOUNT
    cell.alignment = ALIGN_RIGHT
    if is_debit:
        cell.font = FONT_DEBIT
    elif is_credit:
        cell.font = FONT_CREDIT


def auto_fit_columns(ws, min_width: int = 8, max_width: int = 30):
    """自動調整欄寬（近似）"""
    for col_cells in ws.columns:
        max_len = min_width
        col_letter = col_cells[0].column_letter
        for cell in col_cells:
            if cell.value:
                # 中文字約佔 2 個字元寬
                text = str(cell.value)
                length = sum(2 if ord(c) > 127 else 1 for c in text)
                max_len = max(max_len, length + 2)
        ws.column_dimensions[col_letter].width = min(max_len, max_width)
