"""validator 單元測試"""

import pytest
from datetime import date

from src.models import JournalEntry, Voucher, AccountMaster, ValidationError
from src.processor.validator import validate_vouchers, has_critical_errors


class TestValidateVouchers:
    """validate_vouchers 測試"""

    def test_balanced_voucher_no_errors(self, sample_accounts):
        """借貸平衡的傳票 → 無借貸不平錯誤"""
        vouchers = [
            Voucher(date=date(2025, 1, 5), entries=[
                JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借"),
                JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
            ]),
        ]
        errors = validate_vouchers(vouchers, sample_accounts)
        balance_errors = [e for e in errors if e.error_type == "借貸不平"]
        assert len(balance_errors) == 0

    def test_unbalanced_voucher(self, sample_accounts):
        """借貸不平衡 → CRITICAL"""
        vouchers = [
            Voucher(date=date(2025, 1, 5), entries=[
                JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收入", 30000, 0, "借"),
                JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 25000, "貸"),
            ]),
        ]
        errors = validate_vouchers(vouchers, sample_accounts)
        balance_errors = [e for e in errors if e.error_type == "借貸不平"]
        assert len(balance_errors) == 1
        assert balance_errors[0].severity == "CRITICAL"
        assert "5,000" in balance_errors[0].error_message

    def test_null_date_entry(self, sample_accounts):
        """日期為 None → CRITICAL"""
        vouchers = [
            Voucher(date=None, entries=[
                JournalEntry(5, None, "", "1111", "現金", "測試", 1000, 0, "借"),
            ]),
        ]
        errors = validate_vouchers(vouchers, sample_accounts)
        date_errors = [e for e in errors if e.error_type == "日期錯誤"]
        assert len(date_errors) == 1
        assert date_errors[0].severity == "CRITICAL"

    def test_blank_summary_warning(self, sample_accounts):
        """空白摘要 → WARNING"""
        vouchers = [
            Voucher(date=date(2025, 1, 5), entries=[
                JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "", 30000, 0, "借"),
                JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收入", 0, 30000, "貸"),
            ]),
        ]
        errors = validate_vouchers(vouchers, sample_accounts)
        blank_errors = [e for e in errors if e.error_type == "空白摘要"]
        assert len(blank_errors) == 1
        assert blank_errors[0].severity == "WARNING"

    def test_empty_voucher_list(self, sample_accounts):
        """空傳票清單不應出錯"""
        errors = validate_vouchers([], sample_accounts)
        assert errors == []

    def test_multiple_vouchers_mixed(self, sample_accounts):
        """多張傳票，一好一壞"""
        vouchers = [
            Voucher(date=date(2025, 1, 5), entries=[
                JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "OK", 30000, 0, "借"),
                JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "OK", 0, 30000, "貸"),
            ]),
            Voucher(date=date(2025, 1, 10), entries=[
                JournalEntry(8, date(2025, 1, 10), "", "8110", "薪資支出", "差", 50000, 0, "借"),
                JournalEntry(9, date(2025, 1, 10), "", "1111", "現金", "差", 0, 40000, "貸"),
            ]),
        ]
        errors = validate_vouchers(vouchers, sample_accounts)
        balance_errors = [e for e in errors if e.error_type == "借貸不平"]
        assert len(balance_errors) == 1  # 只有第二張不平


class TestHasCriticalErrors:
    """has_critical_errors 測試"""

    def test_no_errors(self):
        assert has_critical_errors([]) is False

    def test_only_warnings(self):
        errors = [
            ValidationError("5", "", "", "", "空白摘要", "空白", "WARNING"),
        ]
        assert has_critical_errors(errors) is False

    def test_has_critical(self):
        errors = [
            ValidationError("5", "", "", "", "借貸不平", "差額", "CRITICAL"),
        ]
        assert has_critical_errors(errors) is True

    def test_mixed(self):
        errors = [
            ValidationError("5", "", "", "", "空白摘要", "空白", "WARNING"),
            ValidationError("6", "", "", "", "借貸不平", "差額", "CRITICAL"),
        ]
        assert has_critical_errors(errors) is True
