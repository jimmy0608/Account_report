"""voucher_grouper 單元測試"""

import pytest
from datetime import date

from src.models import JournalEntry, Voucher
from src.processor.voucher_grouper import group_vouchers, group_vouchers_by_date


class TestGroupVouchers:
    """group_vouchers 測試"""

    def test_empty_list(self):
        assert group_vouchers([]) == []

    def test_single_voucher(self):
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借"),
            JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
        ]
        vouchers = group_vouchers(entries)
        assert len(vouchers) >= 1
        total_entries = sum(len(v.entries) for v in vouchers)
        assert total_entries == 2

    def test_two_vouchers_different_dates(self):
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借"),
            JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
            JournalEntry(8, date(2025, 1, 10), "", "8110", "薪資支出", "1月薪資", 50000, 0, "借"),
            JournalEntry(9, date(2025, 1, 10), "", "1111", "現金", "1月薪資", 0, 50000, "貸"),
        ]
        vouchers = group_vouchers(entries)
        assert len(vouchers) == 2
        assert vouchers[0].date == date(2025, 1, 5)
        assert vouchers[1].date == date(2025, 1, 10)

    def test_voucher_has_correct_entries(self):
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借"),
            JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
        ]
        vouchers = group_vouchers(entries)
        assert len(vouchers[0].entries) == 2

    def test_same_date_different_voucher_nos(self):
        entries = [
            JournalEntry(5, date(2025, 1, 5), "V001", "1111", "現金", "A", 10000, 0, "借"),
            JournalEntry(6, date(2025, 1, 5), "V001", "4111", "銷貨收入", "A", 0, 10000, "貸"),
            JournalEntry(7, date(2025, 1, 5), "V002", "8110", "薪資支出", "B", 20000, 0, "借"),
            JournalEntry(8, date(2025, 1, 5), "V002", "1111", "現金", "B", 0, 20000, "貸"),
        ]
        vouchers = group_vouchers(entries)
        assert len(vouchers) == 2


class TestGroupVouchersByDate:
    """group_vouchers_by_date 測試"""

    def test_empty_list(self):
        assert group_vouchers_by_date([]) == []

    def test_basic_grouping(self):
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借", has_original_date=True),
            JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
            JournalEntry(10, date(2025, 1, 10), "", "8110", "薪資支出", "1月薪資", 50000, 0, "借", has_original_date=True),
            JournalEntry(11, date(2025, 1, 10), "", "1111", "現金", "1月薪資", 0, 50000, "貸"),
        ]
        vouchers = group_vouchers_by_date(entries)
        assert len(vouchers) == 2

    def test_nonconsecutive_rows_split(self):
        """非連續列號（間隔 > 2）應分為不同傳票"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "A", 10000, 0, "借", has_original_date=True),
            JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "A", 0, 10000, "貸"),
            JournalEntry(20, date(2025, 1, 5), "", "8110", "薪資支出", "B", 20000, 0, "借", has_original_date=True),
            JournalEntry(21, date(2025, 1, 5), "", "1111", "現金", "B", 0, 20000, "貸"),
        ]
        vouchers = group_vouchers_by_date(entries)
        assert len(vouchers) == 2

    def test_consecutive_rows_with_original_date(self):
        """連續列號但有原始日期標記 → 應分為不同傳票（真實資料模式）"""
        entries = [
            JournalEntry(5, date(2025, 1, 5), "", "8110", "薪資支出", "1月薪", 200000, 0, "借", has_original_date=True),
            JournalEntry(6, date(2025, 1, 5), "", "1111", "現金", "", 0, 200000, "貸"),
            JournalEntry(7, date(2025, 1, 31), "", "8120", "租金支出", "1月租金", 50000, 0, "借", has_original_date=True),
            JournalEntry(8, date(2025, 1, 31), "", "1111", "現金", "", 0, 50000, "貸"),
        ]
        vouchers = group_vouchers_by_date(entries)
        assert len(vouchers) == 2
        assert vouchers[0].date == date(2025, 1, 5)
        assert len(vouchers[0].entries) == 2
        assert vouchers[1].date == date(2025, 1, 31)
        assert len(vouchers[1].entries) == 2
