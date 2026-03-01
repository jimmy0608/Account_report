"""ledger_builder 單元測試"""

import pytest
from datetime import date

from src.models import JournalEntry, AccountMaster, OpeningBalance, AccountLedger
from src.processor.ledger_builder import build_ledger


class TestBuildLedger:
    """build_ledger 測試"""

    def test_empty_entries(self, sample_accounts, sample_opening_balances):
        """無分錄但有期初餘額 → 產出只有期初餘額的分類帳"""
        ledgers = build_ledger([], sample_accounts, sample_opening_balances)
        # 應有期初餘額的科目
        codes = {lg.code for lg in ledgers}
        assert "1111" in codes  # 有期初餘額
        cash_ledger = next(lg for lg in ledgers if lg.code == "1111")
        assert cash_ledger.opening_balance == 500000
        assert cash_ledger.closing_balance == 500000  # 無交易，期末=期初
        assert len(cash_ledger.entries) == 0

    def test_single_account_debit_normal(self, sample_accounts):
        """借方正常餘額科目的餘額計算"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借"),
            JournalEntry(9, date(2025, 1, 10), "", "1111", "現金", "支出", 0, 10000, "貸"),
        ]
        ob = {"1111": OpeningBalance("1111", "現金", 100000, "借")}
        ledgers = build_ledger(entries, sample_accounts, ob)

        cash = next(lg for lg in ledgers if lg.code == "1111")
        assert cash.opening_balance == 100000
        assert cash.debit_total == 30000
        assert cash.credit_total == 10000
        # 借方正常：100000 + 30000 - 10000 = 120000
        assert cash.closing_balance == 120000
        assert cash.closing_direction == "借"

    def test_single_account_credit_normal(self, sample_accounts):
        """貸方正常餘額科目的餘額計算"""
        entries = [
            JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
        ]
        ob = {}
        ledgers = build_ledger(entries, sample_accounts, ob)

        revenue = next(lg for lg in ledgers if lg.code == "4111")
        assert revenue.opening_balance == 0
        assert revenue.credit_total == 30000
        # 貸方正常：0 + 30000 - 0 = 30000
        assert revenue.closing_balance == 30000

    def test_running_balance(self, sample_accounts):
        """逐筆餘額正確遞增/遞減"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "A", 30000, 0, "借"),
            JournalEntry(8, date(2025, 1, 10), "", "1111", "現金", "B", 0, 10000, "貸"),
            JournalEntry(10, date(2025, 1, 15), "", "1111", "現金", "C", 5000, 0, "借"),
        ]
        ob = {"1111": OpeningBalance("1111", "現金", 100000, "借")}
        ledgers = build_ledger(entries, sample_accounts, ob)

        cash = next(lg for lg in ledgers if lg.code == "1111")
        assert len(cash.entries) == 3
        # 100000 + 30000 = 130000
        assert cash.entries[0].balance == 130000
        # 130000 - 10000 = 120000
        assert cash.entries[1].balance == 120000
        # 120000 + 5000 = 125000
        assert cash.entries[2].balance == 125000

    def test_sorted_by_sort_order(self, sample_accounts, sample_opening_balances):
        """結果按 sort_order 排序"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "8110", "薪資支出", "薪資", 50000, 0, "借"),
            JournalEntry(6, date(2025, 1, 5), "", "1111", "現金", "薪資", 0, 50000, "貸"),
        ]
        ledgers = build_ledger(entries, sample_accounts, sample_opening_balances)
        codes = [lg.code for lg in ledgers]
        # 1111 (sort=10) 應在 8110 (sort=90) 之前
        assert codes.index("1111") < codes.index("8110")

    def test_no_opening_balance(self, sample_accounts):
        """無期初餘額的科目，期初為 0"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "8110", "薪資支出", "薪資", 50000, 0, "借"),
        ]
        ledgers = build_ledger(entries, sample_accounts, {})
        exp = next(lg for lg in ledgers if lg.code == "8110")
        assert exp.opening_balance == 0
        assert exp.debit_total == 50000
        assert exp.closing_balance == 50000

    def test_count_correct(self, sample_accounts):
        """借方/貸方筆數正確"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "A", 30000, 0, "借"),
            JournalEntry(6, date(2025, 1, 5), "", "1111", "現金", "B", 20000, 0, "借"),
            JournalEntry(8, date(2025, 1, 10), "", "1111", "現金", "C", 0, 10000, "貸"),
        ]
        ledgers = build_ledger(entries, sample_accounts, {})
        cash = next(lg for lg in ledgers if lg.code == "1111")
        assert cash.debit_count == 2
        assert cash.credit_count == 1

    def test_opposite_opening_direction(self, sample_accounts):
        """期初方向與正常餘額相反時，期末方向與金額應正確"""
        ob = {"1111": OpeningBalance("1111", "現金", 100000, "貸")}
        ledgers = build_ledger([], sample_accounts, ob)

        cash = next(lg for lg in ledgers if lg.code == "1111")
        assert cash.opening_balance == 100000
        assert cash.opening_direction == "貸"
        assert cash.closing_balance == 100000
        assert cash.closing_direction == "貸"

    def test_unknown_account_excluded(self, sample_accounts):
        """不在科目主檔中的科目不應產生分類帳"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "9999", "不存在", "X", 10000, 0, "借"),
        ]
        ledgers = build_ledger(entries, sample_accounts, {})
        codes = {lg.code for lg in ledgers}
        assert "9999" not in codes
