"""報表輸出總控 — 協調所有工作表的產生"""

from pathlib import Path
from openpyxl import Workbook

from ..models import JournalEntry, AccountLedger, AccountBalance, ValidationError
from .index_sheet import write_index_sheet
from .journal_sheet import write_journal_sheet
from .ledger_sheet import write_ledger_sheet
from .trial_balance_sheet import write_trial_balance_sheet
from .balance_sheet import write_balance_sheet
from .income_sheet import write_income_sheet
from .error_sheet import write_error_sheet


def write_full_output(
    output_path: Path,
    company_name: str,
    period_info: str,
    entries: list[JournalEntry],
    ledgers: list[AccountLedger],
    balances: list[AccountBalance],
    errors: list[ValidationError],
):
    """
    產生完整報表（7 個工作表）。
    """
    wb = Workbook()
    # 移除預設工作表
    wb.remove(wb.active)
    normalized_period = _normalize_period_info_for_report(period_info)

    # 1. 先寫分類帳（取得科目位置 map）
    ledger_row_map = write_ledger_sheet(wb, ledgers, company_name, normalized_period)

    # 2. 寫 INDEX（使用分類帳位置 map）
    write_index_sheet(wb, ledgers, company_name, normalized_period, ledger_row_map)

    # 3. 日記帳整理
    write_journal_sheet(wb, entries, company_name, normalized_period)

    # 4. 科目餘額表
    write_trial_balance_sheet(wb, balances, company_name, normalized_period)

    # 5. 資產負債表
    write_balance_sheet(wb, balances, company_name, normalized_period)

    # 6. 損益表
    write_income_sheet(wb, balances, company_name, normalized_period)

    # 7. 錯誤清單
    write_error_sheet(wb, errors, company_name)

    # 調整工作表順序：INDEX 排第一
    _reorder_sheets(wb)

    wb.save(str(output_path))
    return output_path


def write_error_only_output(
    output_path: Path,
    company_name: str,
    period_info: str,
    entries: list[JournalEntry],
    errors: list[ValidationError],
):
    """
    僅產出錯誤清單 + 日記帳整理（有重大錯誤時）。
    """
    wb = Workbook()
    wb.remove(wb.active)
    normalized_period = _normalize_period_info_for_report(period_info)

    # 錯誤清單
    write_error_sheet(wb, errors, company_name)

    # 日記帳整理（方便使用者對照）
    write_journal_sheet(wb, entries, company_name, normalized_period)

    wb.save(str(output_path))
    return output_path


def _reorder_sheets(wb: Workbook):
    """將 INDEX 移到第一個位置"""
    from ..config import OUTPUT_SHEET_INDEX
    if OUTPUT_SHEET_INDEX in wb.sheetnames:
        idx = wb.sheetnames.index(OUTPUT_SHEET_INDEX)
        if idx != 0:
            wb.move_sheet(OUTPUT_SHEET_INDEX, offset=-idx)


def _normalize_period_info_for_report(period_info: str) -> str:
    """移除期間字串前綴，避免工作表標題重覆顯示「期間：」"""
    text = str(period_info or "").strip()
    while text.startswith("期間：") or text.startswith("期間:"):
        text = text[3:].lstrip("：:").strip()
    return text
