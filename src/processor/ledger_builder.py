"""分類帳產生 — 依科目彙整明細並計算餘額"""

from ..models import (
    JournalEntry, AccountMaster, OpeningBalance,
    AccountLedger, LedgerEntry,
)


def build_ledger(
    entries: list[JournalEntry],
    accounts: dict[str, AccountMaster],
    opening_balances: dict[str, OpeningBalance],
) -> list[AccountLedger]:
    """
    依科目產生分類帳。
    回傳按排序順序排列的 AccountLedger 清單。
    """
    # 收集所有需要的科目（有期初餘額 或 有分錄）
    all_codes: set[str] = set()
    all_codes.update(opening_balances.keys())
    all_codes.update(e.account_code for e in entries if e.account_code)

    # 只處理科目主檔中存在的科目
    valid_codes = {c for c in all_codes if c in accounts}

    # 依科目分組分錄
    entries_by_code: dict[str, list[JournalEntry]] = {}
    for e in entries:
        if e.account_code in valid_codes:
            entries_by_code.setdefault(e.account_code, []).append(e)

    # 建立分類帳
    ledgers: list[AccountLedger] = []

    for code in valid_codes:
        acct = accounts[code]
        ob = opening_balances.get(code)
        opening = ob.amount if ob else 0.0
        opening_dir = ob.direction if ob else acct.normal_balance

        is_debit_normal = acct.normal_balance == '借'

        # 科目分錄依日期排序
        code_entries = entries_by_code.get(code, [])
        code_entries.sort(key=lambda e: (e.date or _MIN_DATE, e.row_number))

        # 逐筆計算餘額
        balance = _to_signed_balance(opening, opening_dir, acct.normal_balance)
        ledger_entries: list[LedgerEntry] = []
        debit_count = 0
        debit_total = 0.0
        credit_count = 0
        credit_total = 0.0

        for e in code_entries:
            if e.debit_amount > 0:
                debit_count += 1
                debit_total += e.debit_amount
            if e.credit_amount > 0:
                credit_count += 1
                credit_total += e.credit_amount

            if is_debit_normal:
                balance = balance + e.debit_amount - e.credit_amount
            else:
                balance = balance + e.credit_amount - e.debit_amount

            bal_dir = '借' if balance >= 0 else '貸'
            if not is_debit_normal:
                bal_dir = '貸' if balance >= 0 else '借'

            ledger_entries.append(LedgerEntry(
                date=e.date,
                voucher_no=e.voucher_no,
                summary=e.summary,
                debit_amount=e.debit_amount,
                credit_amount=e.credit_amount,
                balance=abs(balance),
                balance_direction=bal_dir,
            ))

        # 計算期末餘額
        closing = _to_signed_balance(opening, opening_dir, acct.normal_balance)
        if is_debit_normal:
            closing = closing + debit_total - credit_total
        else:
            closing = closing + credit_total - debit_total

        closing_dir = acct.normal_balance if closing >= 0 else (
            '貸' if acct.normal_balance == '借' else '借'
        )

        ledgers.append(AccountLedger(
            code=code,
            name=acct.name,
            category=acct.category,
            normal_balance=acct.normal_balance,
            opening_balance=opening,
            opening_direction=opening_dir,
            sort_order=acct.sort_order,
            entries=ledger_entries,
            debit_count=debit_count,
            debit_total=debit_total,
            credit_count=credit_count,
            credit_total=credit_total,
            closing_balance=abs(closing),
            closing_direction=closing_dir,
        ))

    # 排序：先依 sort_order，再依代碼
    ledgers.sort(key=lambda l: (l.sort_order, l.code))
    return ledgers


from datetime import date as _date_type
_MIN_DATE = _date_type(1900, 1, 1)


def _to_signed_balance(
    amount: float,
    direction: str,
    normal_balance: str,
) -> float:
    """將金額依方向轉為相對於正常餘額的帶符號值。"""
    return amount if direction == normal_balance else -amount
