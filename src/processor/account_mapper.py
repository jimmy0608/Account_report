"""科目對照與標準化 — 將原始列轉換為標準 JournalEntry"""

from ..models import (
    RawJournalRow, JournalEntry, AccountMaster, ValidationError,
)
from ..utils.account_parser import parse_account_code
from ..utils.date_utils import parse_roc_date
from ..utils.number_utils import parse_amount


def map_entries(
    raw_rows: list[RawJournalRow],
    accounts: dict[str, AccountMaster],
    mappings: dict[str, str],
) -> tuple[list[JournalEntry], list[ValidationError]]:
    """
    科目對照 + 日期解析 + 金額解析。
    回傳 (entries, errors)
    """
    entries: list[JournalEntry] = []
    errors: list[ValidationError] = []
    current_date = None
    _has_original_date = False

    for raw in raw_rows:
        # === 日期繼承 ===
        _has_original_date = False
        if raw.date_value is not None and str(raw.date_value).strip():
            parsed = parse_roc_date(raw.date_value)
            if parsed:
                current_date = parsed
                _has_original_date = True
            else:
                errors.append(ValidationError(
                    row_number=str(raw.row_number),
                    date_value=str(raw.date_value),
                    account_value=raw.debit_account or raw.credit_account,
                    summary_value=raw.summary,
                    error_type="日期錯誤",
                    error_message=f"日期「{raw.date_value}」無法解析為有效日期",
                    severity="CRITICAL",
                ))

        # === 處理借方分錄（E 欄有值）===
        if raw.debit_account:
            d_amt = parse_amount(raw.debit_amount)
            if raw.debit_amount is not None and d_amt is None:
                errors.append(_amount_error(raw, raw.debit_amount, "借方"))
                d_amt = 0.0
            _create_entry(
                entries, errors, raw, current_date,
                side="借",
                account_text=raw.debit_account,
                debit_amount=d_amt or 0.0,
                credit_amount=0.0,
                accounts=accounts,
                mappings=mappings,
                has_original_date=_has_original_date,
            )

        # === 處理貸方分錄（F 欄有值）===
        if raw.credit_account:
            c_amt = parse_amount(raw.credit_amount)
            if raw.credit_amount is not None and c_amt is None:
                errors.append(_amount_error(raw, raw.credit_amount, "貸方"))
                c_amt = 0.0
            _create_entry(
                entries, errors, raw, current_date,
                side="貸",
                account_text=raw.credit_account,
                debit_amount=0.0,
                credit_amount=c_amt or 0.0,
                accounts=accounts,
                mappings=mappings,
                has_original_date=_has_original_date,
            )

    return entries, errors


def _create_entry(
    entries: list[JournalEntry],
    errors: list[ValidationError],
    raw: RawJournalRow,
    current_date,
    side: str,
    account_text: str,
    debit_amount: float,
    credit_amount: float,
    accounts: dict[str, AccountMaster],
    mappings: dict[str, str],
    has_original_date: bool = False,
):
    """建立一筆 JournalEntry，含科目解析"""
    code, name = parse_account_code(account_text)
    original_account = ""

    # 0. 先查全文對照表（處理同代碼不同名稱的衝突）
    if account_text in mappings:
        resolved_code = mappings[account_text]
        resolved_name = accounts[resolved_code].name if resolved_code in accounts else name
        original_account = account_text
    # 1. 代碼直接匹配科目主檔（且名稱相符或名稱為空）
    elif code and code in accounts and (
        not name or accounts[code].name == name
    ):
        resolved_code = code
        resolved_name = accounts[code].name
    # 2. 代碼存在但名稱不符 → 視為代碼匹配但記錄警告
    elif code and code in accounts:
        resolved_code = code
        resolved_name = accounts[code].name
        original_account = account_text
    # 3. 純名稱部分查對照表
    elif name and name in mappings:
        resolved_code = mappings[name]
        resolved_name = accounts[resolved_code].name if resolved_code in accounts else name
        original_account = account_text
    else:
        resolved_code = code
        resolved_name = name
        # 找不到 → 錯誤
        if not code or code not in accounts:
            errors.append(ValidationError(
                row_number=str(raw.row_number),
                date_value=str(raw.date_value) if raw.date_value else "",
                account_value=account_text,
                summary_value=raw.summary,
                error_type="科目不存在",
                error_message=f"科目「{account_text}」不在科目主檔中，也無對照表對應",
                severity="CRITICAL",
            ))

    # 對照轉換的警告
    if original_account:
        errors.append(ValidationError(
            row_number=str(raw.row_number),
            date_value=str(raw.date_value) if raw.date_value else "",
            account_value=original_account,
            summary_value=raw.summary,
            error_type="科目經對照轉換",
            error_message=f"科目「{original_account}」已轉換為「{resolved_code} {resolved_name}」",
            severity="WARNING",
        ))

    entries.append(JournalEntry(
        row_number=raw.row_number,
        date=current_date,
        voucher_no=raw.voucher_no,
        account_code=resolved_code,
        account_name=resolved_name,
        summary=raw.summary,
        debit_amount=debit_amount,
        credit_amount=credit_amount,
        side=side,
        original_account=original_account,
        has_original_date=has_original_date,
    ))


def _amount_error(raw: RawJournalRow, raw_value, side_name: str) -> ValidationError:
    return ValidationError(
        row_number=str(raw.row_number),
        date_value=str(raw.date_value) if raw.date_value else "",
        account_value=raw.debit_account or raw.credit_account,
        summary_value=raw.summary,
        error_type="金額格式錯誤",
        error_message=f"{side_name}金額「{raw_value}」不是有效數字",
        severity="CRITICAL",
    )
