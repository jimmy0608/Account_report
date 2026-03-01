"""balance_calc 單元測試"""

import pytest

from src.models import AccountLedger, AccountBalance
from src.processor.balance_calc import (
    calculate_balances,
    get_category_subtotals,
    get_net_income,
)


def _make_ledger(
    code,
    name,
    category,
    opening,
    debit_total,
    credit_total,
    closing,
    sort_order=0,
    opening_direction=None,
    closing_direction=None,
    normal_balance=None,
):
    """快速建立 AccountLedger"""
    normal_balance = normal_balance or ("借" if category in ("資產", "費用") else "貸")
    return AccountLedger(
        code=code,
        name=name,
        category=category,
        normal_balance=normal_balance,
        opening_balance=opening,
        opening_direction=opening_direction or normal_balance,
        sort_order=sort_order,
        entries=[],
        debit_count=1 if debit_total else 0,
        debit_total=debit_total,
        credit_count=1 if credit_total else 0,
        credit_total=credit_total,
        closing_balance=closing,
        closing_direction=closing_direction or normal_balance,
    )


class TestCalculateBalances:
    """calculate_balances 測試"""

    def test_basic(self):
        ledgers = [
            _make_ledger("1111", "現金", "資產", 500000, 30000, 50000, 480000),
            _make_ledger("4111", "銷貨收入", "收入", 0, 0, 30000, 30000),
        ]
        balances = calculate_balances(ledgers)
        assert len(balances) == 2
        assert isinstance(balances[0], AccountBalance)
        assert balances[0].code == "1111"
        assert balances[0].closing_balance == 480000
        assert balances[1].code == "4111"
        assert balances[1].closing_balance == 30000

    def test_empty_ledgers(self):
        assert calculate_balances([]) == []

    def test_convert_opposite_direction_to_negative(self):
        ledgers = [
            _make_ledger(
                "1111", "現金", "資產",
                opening=100000,
                debit_total=0,
                credit_total=0,
                closing=50000,
                opening_direction="貸",
                closing_direction="貸",
            )
        ]
        balances = calculate_balances(ledgers)
        assert balances[0].opening_balance == -100000
        assert balances[0].closing_balance == -50000

    def test_contra_asset_is_negative_by_category_rule(self):
        ledgers = [
            _make_ledger(
                "1432", "累計折舊-房屋", "資產",
                opening=702777,
                debit_total=0,
                credit_total=122222,
                closing=824999,
                opening_direction="貸",
                closing_direction="貸",
                normal_balance="貸",
            )
        ]
        balances = calculate_balances(ledgers)
        assert balances[0].opening_balance == -702777
        assert balances[0].closing_balance == -824999


class TestGetCategorySubtotals:
    """get_category_subtotals 測試"""

    def test_single_category(self):
        balances = [
            AccountBalance("1111", "現金", "資產", 10, 500000, 1, 30000, 1, 50000, 480000),
            AccountBalance("1131", "應收帳款", "資產", 20, 200000, 0, 0, 0, 0, 200000),
        ]
        subs = get_category_subtotals(balances)
        assert "資產" in subs
        assert subs["資產"]["opening"] == 700000
        assert subs["資產"]["closing"] == 680000

    def test_multiple_categories(self):
        balances = [
            AccountBalance("1111", "現金", "資產", 10, 500000, 1, 30000, 1, 50000, 480000),
            AccountBalance("4111", "銷貨收入", "收入", 70, 0, 0, 0, 1, 30000, 30000),
        ]
        subs = get_category_subtotals(balances)
        assert "資產" in subs
        assert "收入" in subs

    def test_empty_balances(self):
        assert get_category_subtotals([]) == {}


class TestGetNetIncome:
    """get_net_income 測試"""

    def test_profit(self):
        balances = [
            AccountBalance("4111", "銷貨收入", "收入", 70, 0, 0, 0, 1, 100000, 100000),
            AccountBalance("8110", "薪資支出", "費用", 90, 0, 1, 60000, 0, 0, 60000),
        ]
        assert get_net_income(balances) == 40000  # 100000 - 60000

    def test_loss(self):
        balances = [
            AccountBalance("4111", "銷貨收入", "收入", 70, 0, 0, 0, 1, 30000, 30000),
            AccountBalance("8110", "薪資支出", "費用", 90, 0, 1, 60000, 0, 0, 60000),
        ]
        assert get_net_income(balances) == -30000  # 30000 - 60000

    def test_no_income_no_expense(self):
        balances = [
            AccountBalance("1111", "現金", "資產", 10, 500000, 0, 0, 0, 0, 500000),
        ]
        assert get_net_income(balances) == 0
