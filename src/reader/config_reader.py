"""讀取 系統設定檔.xlsx — 科目主檔、科目對照表、期初餘額"""

import openpyxl
from pathlib import Path

from ..models import AccountMaster, OpeningBalance
from ..utils.account_parser import infer_account_type
from ..utils.number_utils import parse_amount
from ..config import (
    ACCOUNT_MASTER_SHEET,
    ACCOUNT_MAPPING_SHEET,
    OPENING_BALANCE_SHEET,
)


def read_account_master(ws) -> dict[str, AccountMaster]:
    """讀取科目主檔工作表，回傳 {科目代碼: AccountMaster}"""
    accounts: dict[str, AccountMaster] = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue

        code = str(row[0]).strip()
        name = str(row[1]).strip() if len(row) > 1 and row[1] else ""
        category = str(row[2]).strip() if len(row) > 2 and row[2] else ""
        normal_bal = str(row[3]).strip() if len(row) > 3 and row[3] else ""
        sort_order = int(row[4]) if len(row) > 4 and row[4] else 0

        # 自動推斷類別 / 正常餘額
        if not category or not normal_bal:
            inferred_cat, inferred_dir = infer_account_type(code)
            category = category or inferred_cat
            normal_bal = normal_bal or inferred_dir

        accounts[code] = AccountMaster(
            code=code,
            name=name,
            category=category,
            normal_balance=normal_bal,
            sort_order=sort_order,
        )

    return accounts


def read_account_mapping(ws) -> dict[str, str]:
    """讀取科目對照表，回傳 {原始科目名稱: 標準科目代碼}"""
    mappings: dict[str, str] = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        original = str(row[0]).strip()
        code = str(row[1]).strip() if len(row) > 1 and row[1] else ""
        if original and code:
            mappings[original] = code

    return mappings


def read_opening_balances(ws) -> dict[str, OpeningBalance]:
    """讀取期初餘額，回傳 {科目代碼: OpeningBalance}"""
    balances: dict[str, OpeningBalance] = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue

        code = str(row[0]).strip()
        name = str(row[1]).strip() if len(row) > 1 and row[1] else ""
        amount = parse_amount(row[2]) if len(row) > 2 else 0.0
        direction = str(row[3]).strip() if len(row) > 3 and row[3] else "借"

        if amount is None:
            amount = 0.0

        balances[code] = OpeningBalance(
            code=code,
            name=name,
            amount=amount,
            direction=direction,
        )

    return balances


def load_config(
    config_path: Path,
) -> tuple[dict[str, AccountMaster], dict[str, str], dict[str, OpeningBalance]]:
    """
    載入設定檔（全部三個工作表）。
    回傳 (accounts, mappings, opening_balances)
    """
    wb = openpyxl.load_workbook(str(config_path), read_only=True, data_only=True)
    try:
        # 科目主檔（必須存在）
        if ACCOUNT_MASTER_SHEET not in wb.sheetnames:
            raise ValueError(f"設定檔缺少「{ACCOUNT_MASTER_SHEET}」工作表")
        accounts = read_account_master(wb[ACCOUNT_MASTER_SHEET])

        # 科目對照表（選填）
        if ACCOUNT_MAPPING_SHEET in wb.sheetnames:
            mappings = read_account_mapping(wb[ACCOUNT_MAPPING_SHEET])
        else:
            mappings = {}

        # 期初餘額（選填）
        if OPENING_BALANCE_SHEET in wb.sheetnames:
            balances = read_opening_balances(wb[OPENING_BALANCE_SHEET])
        else:
            balances = {}

        return accounts, mappings, balances
    finally:
        wb.close()
