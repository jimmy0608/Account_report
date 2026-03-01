"""讀取帳務資料.xlsx — 日記帳"""

import openpyxl
from pathlib import Path

from ..models import RawJournalRow
from ..config import (
    JOURNAL_SHEET_NAME,
    JOURNAL_COL,
    JOURNAL_COMPANY_ROW,
    JOURNAL_PERIOD_ROW,
    JOURNAL_DATA_START_ROW,
)


def read_journal(journal_path: Path) -> tuple[str, str, list[RawJournalRow]]:
    """
    讀取日記帳 Excel。
    回傳 (company_name, period_info, raw_rows)
    """
    wb = openpyxl.load_workbook(str(journal_path), read_only=True, data_only=True)

    if JOURNAL_SHEET_NAME not in wb.sheetnames:
        wb.close()
        raise ValueError(f"日記帳檔案缺少「{JOURNAL_SHEET_NAME}」工作表")

    ws = wb[JOURNAL_SHEET_NAME]

    # 讀全部列（read_only 模式需一次取完）
    all_rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # --- 標題區 ---
    company_name = _get_cell(all_rows, JOURNAL_COMPANY_ROW - 1, 0)
    period_info = _join_nonempty(all_rows, JOURNAL_PERIOD_ROW - 1)

    # --- 資料列 ---
    col = JOURNAL_COL
    raw_rows: list[RawJournalRow] = []

    for row_idx in range(JOURNAL_DATA_START_ROW - 1, len(all_rows)):
        row = all_rows[row_idx]
        excel_row = row_idx + 1  # 轉 1-based

        date_val = _safe(row, col['date'])
        voucher_no = _safe(row, col['voucher_no'])
        debit_acct = _safe(row, col['debit_acct'])
        credit_acct = _safe(row, col['credit_acct'])
        summary = _safe(row, col['summary'])
        debit_amt = _safe(row, col['debit_amt'])
        credit_amt = _safe(row, col['credit_amt'])

        # 全空列跳過
        if not any([debit_acct, credit_acct, debit_amt, credit_amt]):
            continue

        raw_rows.append(RawJournalRow(
            row_number=excel_row,
            date_value=date_val,
            voucher_no=str(voucher_no).strip() if voucher_no else "",
            debit_account=str(debit_acct).strip() if debit_acct else "",
            credit_account=str(credit_acct).strip() if credit_acct else "",
            summary=str(summary).strip() if summary else "",
            debit_amount=debit_amt,
            credit_amount=credit_amt,
        ))

    return company_name, period_info, raw_rows


# ---- helpers ----

def _safe(row: tuple, col_idx: int):
    """安全取值"""
    if col_idx < len(row):
        return row[col_idx]
    return None


def _get_cell(all_rows: list, row_idx: int, col_idx: int) -> str:
    """取得指定位置的值"""
    if row_idx < len(all_rows):
        row = all_rows[row_idx]
        val = _safe(row, col_idx)
        return str(val).strip() if val else ""
    return ""


def _join_nonempty(all_rows: list, row_idx: int) -> str:
    """將該列所有非空值串接（用於期間列等多欄資訊）"""
    if row_idx < len(all_rows):
        parts = []
        for cell in all_rows[row_idx]:
            if cell is not None:
                s = str(cell).strip()
                if s:
                    parts.append(s)
        return "".join(parts)
    return ""
