"""資料模型定義 — 所有模組共用的資料結構"""

from dataclasses import dataclass, field
from datetime import date


# ============================================================
# 設定檔相關
# ============================================================

@dataclass
class AccountMaster:
    """科目主檔"""
    code: str
    name: str
    category: str           # 資產/負債/權益/收入/費用
    normal_balance: str      # 借/貸
    sort_order: int = 0


@dataclass
class AccountMapping:
    """科目對照表"""
    original_name: str
    standard_code: str
    standard_name: str = ""


@dataclass
class OpeningBalance:
    """期初餘額"""
    code: str
    name: str
    amount: float
    direction: str           # 借/貸


# ============================================================
# 日記帳相關
# ============================================================

@dataclass
class RawJournalRow:
    """日記帳原始列（從 Excel 直接讀取）"""
    row_number: int          # Excel 列號（1-based）
    date_value: object       # 原始日期值
    voucher_no: str
    debit_account: str       # E 欄原始值
    credit_account: str      # F 欄原始值
    summary: str
    debit_amount: object     # J 欄原始值
    credit_amount: object    # L 欄原始值


@dataclass
class JournalEntry:
    """標準化後的日記帳分錄"""
    row_number: int
    date: date | None
    voucher_no: str
    account_code: str
    account_name: str
    summary: str
    debit_amount: float
    credit_amount: float
    side: str                # 借/貸
    original_account: str = ""   # 對照轉換前的原始寫法
    has_original_date: bool = False  # 原始列是否有日期（用於傳票分組）


@dataclass
class Voucher:
    """傳票（一組借貸分錄）"""
    date: date | None
    voucher_no: str = ""
    entries: list[JournalEntry] = field(default_factory=list)

    @property
    def debit_total(self) -> float:
        return sum(e.debit_amount for e in self.entries)

    @property
    def credit_total(self) -> float:
        return sum(e.credit_amount for e in self.entries)

    @property
    def is_balanced(self) -> bool:
        return abs(self.debit_total - self.credit_total) < 0.01

    @property
    def row_range(self) -> str:
        if not self.entries:
            return ""
        rows = [e.row_number for e in self.entries]
        if rows[0] == rows[-1]:
            return str(rows[0])
        return f"{rows[0]}~{rows[-1]}"


# ============================================================
# 錯誤
# ============================================================

@dataclass
class ValidationError:
    """驗證錯誤"""
    row_number: str          # 可能是範圍如 "78~82"
    date_value: str
    account_value: str
    summary_value: str
    error_type: str          # 日期錯誤/科目不存在/金額格式錯誤/借貸不平
    error_message: str
    severity: str            # CRITICAL / WARNING


# ============================================================
# 分類帳 & 餘額
# ============================================================

@dataclass
class LedgerEntry:
    """分類帳明細"""
    date: date | None
    voucher_no: str
    summary: str
    debit_amount: float
    credit_amount: float
    balance: float
    balance_direction: str   # 借/貸


@dataclass
class AccountLedger:
    """單一科目的分類帳"""
    code: str
    name: str
    category: str
    normal_balance: str      # 借/貸
    opening_balance: float
    opening_direction: str
    sort_order: int = 0
    entries: list[LedgerEntry] = field(default_factory=list)
    debit_count: int = 0
    debit_total: float = 0.0
    credit_count: int = 0
    credit_total: float = 0.0
    closing_balance: float = 0.0
    closing_direction: str = ""


@dataclass
class AccountBalance:
    """科目餘額表用"""
    code: str
    name: str
    category: str
    sort_order: int
    opening_balance: float
    debit_count: int
    debit_total: float
    credit_count: int
    credit_total: float
    closing_balance: float
