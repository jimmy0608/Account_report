"""錯誤清單工作表"""

from datetime import datetime
from openpyxl import Workbook

from ..models import ValidationError
from ..config import OUTPUT_SHEET_ERRORS, OUTPUT_SHEET_INDEX
from .excel_styles import (
    FONT_TITLE, FONT_DATA, FONT_LINK,
    FONT_ERROR_CRITICAL, FONT_ERROR_WARNING,
    FILL_ERROR, ALIGN_CENTER, ALIGN_LEFT,
    THIN_BORDER,
    apply_header_style, write_title, auto_fit_columns,
)


def write_error_sheet(
    wb: Workbook,
    errors: list[ValidationError],
    company_name: str,
):
    """寫入錯誤清單"""
    ws = wb.create_sheet(title=OUTPUT_SHEET_ERRORS)

    # === 標題區 ===
    write_title(ws, 1, 1, f"{company_name} — 匯入檢查 — 錯誤清單")
    ws.cell(row=2, column=1,
            value=f"執行時間：{datetime.now().strftime('%Y/%m/%d %H:%M')}").font = FONT_DATA

    # === 欄位標題（第 3 列）===
    headers = ['錯誤編號', '原始列號', '日期', '科目',
               '摘要', '錯誤類別', '錯誤說明', '嚴重程度']
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=3, column=col_idx, value=h)
    apply_header_style(ws, 3, len(headers))

    MAX_COL = len(headers)

    # === 資料列 ===
    if not errors:
        ws.cell(row=4, column=1, value="✅ 無錯誤").font = FONT_DATA
    else:
        row = 4
        for idx, err in enumerate(errors, 1):
            ws.cell(row=row, column=1, value=idx).alignment = ALIGN_CENTER
            ws.cell(row=row, column=2, value=err.row_number).alignment = ALIGN_CENTER
            ws.cell(row=row, column=3, value=err.date_value).alignment = ALIGN_CENTER
            ws.cell(row=row, column=4, value=err.account_value).alignment = ALIGN_LEFT
            ws.cell(row=row, column=5, value=err.summary_value).alignment = ALIGN_LEFT
            ws.cell(row=row, column=6, value=err.error_type).alignment = ALIGN_CENTER
            ws.cell(row=row, column=7, value=err.error_message).alignment = ALIGN_LEFT

            # 嚴重程度
            severity_text = "🔴 重大" if err.severity == "CRITICAL" else "🟡 警告"
            sev_cell = ws.cell(row=row, column=8, value=severity_text)
            sev_cell.alignment = ALIGN_CENTER
            sev_cell.font = (
                FONT_ERROR_CRITICAL if err.severity == "CRITICAL"
                else FONT_ERROR_WARNING
            )

            # 框線
            for c in range(1, MAX_COL + 1):
                ws.cell(row=row, column=c).border = THIN_BORDER
                if ws.cell(row=row, column=c).font == FONT_DATA:
                    pass

            # 重大錯誤底色
            if err.severity == "CRITICAL":
                for c in range(1, MAX_COL + 1):
                    ws.cell(row=row, column=c).fill = FILL_ERROR

            row += 1

        # 統計
        row += 1
        critical_count = sum(1 for e in errors if e.severity == "CRITICAL")
        warning_count = sum(1 for e in errors if e.severity == "WARNING")
        ws.cell(row=row, column=1,
                value=f"共 {len(errors)} 筆：🔴 重大 {critical_count} 筆，🟡 警告 {warning_count} 筆"
                ).font = FONT_DATA

    # === 底部連結 ===
    last_row = ws.max_row + 2
    cell = ws.cell(row=last_row, column=1, value="🔍 回INDEX")
    cell.font = FONT_LINK
    cell.hyperlink = f"#'{OUTPUT_SHEET_INDEX}'!A1"

    # === 凍結 & 欄寬 ===
    ws.freeze_panes = 'A4'
    auto_fit_columns(ws, max_width=50)

    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
