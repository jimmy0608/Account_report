"""系統設定 — 路徑、常數、欄位對應"""

import sys
from pathlib import Path

# ============================================================
# 檔案名稱
# ============================================================
DEFAULT_JOURNAL_FILE = "帳務資料.xlsx"
DEFAULT_CONFIG_FILE = "系統設定檔.xlsx"
DEFAULT_OUTPUT_FILE = "公司報表產出檔.xlsx"

# ============================================================
# 工作表名稱 — 日記帳檔案
# ============================================================
JOURNAL_SHEET_NAME = "日記帳"
PANEL_SHEET_NAME = "操作面板"

# ============================================================
# 工作表名稱 — 設定檔
# ============================================================
ACCOUNT_MASTER_SHEET = "科目主檔"
ACCOUNT_MAPPING_SHEET = "科目對照表"
OPENING_BALANCE_SHEET = "期初餘額"

# ============================================================
# 工作表名稱 — 輸出檔
# ============================================================
OUTPUT_SHEET_INDEX = "INDEX"
OUTPUT_SHEET_JOURNAL = "日記帳整理"
OUTPUT_SHEET_LEDGER = "合併分類帳"
OUTPUT_SHEET_TRIAL_BALANCE = "科目餘額表"
OUTPUT_SHEET_BALANCE_SHEET = "資產負債表"
OUTPUT_SHEET_INCOME = "損益表"
OUTPUT_SHEET_ERRORS = "錯誤清單"

# ============================================================
# 日記帳欄位對應（0-based column index）
# ============================================================
JOURNAL_COL = {
    'date': 0,          # A
    'voucher_no': 2,    # C
    'debit_acct': 4,    # E
    'credit_acct': 5,   # F
    'summary': 7,       # H
    'debit_amt': 9,     # J
    'credit_amt': 11,   # L
}

# 日記帳標題列（1-based）
JOURNAL_COMPANY_ROW = 1
JOURNAL_TITLE_ROW = 2
JOURNAL_PERIOD_ROW = 3
JOURNAL_HEADER_ROW = 4
JOURNAL_DATA_START_ROW = 5

# ============================================================
# 會計分類
# ============================================================
CATEGORIES = ['資產', '負債', '權益', '收入', '費用']
DEBIT_CATEGORIES = ['資產', '費用']
CREDIT_CATEGORIES = ['負債', '權益', '收入']

# ============================================================
# 狀態回寫（操作面板）
# ============================================================
PANEL_STATUS_CELL = "B12"


def get_base_dir() -> Path:
    """取得執行檔或腳本所在目錄"""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).parent.parent


def resolve_paths(
    journal_path: str | None = None,
    config_path: str | None = None,
) -> tuple[Path, Path, Path]:
    """解析檔案路徑，回傳 (journal, config, output)"""
    base = get_base_dir()

    journal = Path(journal_path) if journal_path else base / DEFAULT_JOURNAL_FILE
    config = Path(config_path) if config_path else base / DEFAULT_CONFIG_FILE

    # OUTPUT 放在與 journal 同目錄
    output = journal.parent / DEFAULT_OUTPUT_FILE

    return journal, config, output
