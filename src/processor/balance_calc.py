"""科目餘額計算 — 從分類帳彙整"""

from ..models import AccountLedger, AccountBalance
from ..config import DEBIT_CATEGORIES


def calculate_balances(ledgers: list[AccountLedger]) -> list[AccountBalance]:
    """
    從分類帳彙整科目餘額表。
    回傳按排序順序排列的 AccountBalance 清單。
    """
    balances: list[AccountBalance] = []

    for lg in ledgers:
        opening_signed = _to_signed_balance(
            lg.opening_balance,
            lg.opening_direction,
            lg.category,
        )
        closing_signed = _to_signed_balance(
            lg.closing_balance,
            lg.closing_direction,
            lg.category,
        )

        balances.append(AccountBalance(
            code=lg.code,
            name=lg.name,
            category=lg.category,
            sort_order=lg.sort_order,
            opening_balance=opening_signed,
            debit_count=lg.debit_count,
            debit_total=lg.debit_total,
            credit_count=lg.credit_count,
            credit_total=lg.credit_total,
            closing_balance=closing_signed,
        ))

    return balances


def get_category_subtotals(
    balances: list[AccountBalance],
) -> dict[str, dict[str, float]]:
    """
    依類別計算小計。
    回傳: {
        '資產': {'opening': ..., 'debit': ..., 'credit': ..., 'closing': ...},
        ...
    }
    """
    subtotals: dict[str, dict[str, float]] = {}

    for b in balances:
        cat = b.category
        if cat not in subtotals:
            subtotals[cat] = {
                'opening': 0.0,
                'debit': 0.0,
                'credit': 0.0,
                'closing': 0.0,
            }
        subtotals[cat]['opening'] += b.opening_balance
        subtotals[cat]['debit'] += b.debit_total
        subtotals[cat]['credit'] += b.credit_total
        subtotals[cat]['closing'] += b.closing_balance

    return subtotals


def get_net_income(balances: list[AccountBalance]) -> float:
    """計算本期淨利 = 收入合計 - 費用合計"""
    income_total = sum(b.closing_balance for b in balances if b.category == '收入')
    expense_total = sum(b.closing_balance for b in balances if b.category == '費用')
    return income_total - expense_total


def _to_signed_balance(
    amount: float,
    direction: str,
    category: str,
) -> float:
    """將金額依方向轉為相對於科目類別的帶符號值。"""
    expected_direction = '借' if category in DEBIT_CATEGORIES else '貸'
    return amount if direction == expected_direction else -amount
