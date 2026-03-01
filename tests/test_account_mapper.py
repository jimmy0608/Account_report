"""account_mapper 單元測試"""

import pytest
from datetime import date

from src.models import RawJournalRow, AccountMaster
from src.processor.account_mapper import map_entries


class TestMapEntries:
    """map_entries 測試"""

    def test_direct_code_match(self, sample_accounts, sample_mappings):
        """代碼直接匹配科目主檔"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "1111現金", "", "測試", 30000, None),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        assert len(entries) == 1
        assert entries[0].account_code == "1111"
        assert entries[0].account_name == "現金"
        assert entries[0].debit_amount == 30000
        assert entries[0].side == "借"
        # 直接匹配不應有 WARNING
        warnings = [e for e in errors if e.severity == "WARNING"]
        assert len(warnings) == 0

    def test_mapping_table_match(self, sample_accounts, sample_mappings):
        """透過對照表匹配"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "現金", "", "測試", 30000, None),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        assert len(entries) == 1
        assert entries[0].account_code == "1111"
        # 對照轉換應有 WARNING
        warnings = [e for e in errors if e.severity == "WARNING"]
        assert len(warnings) == 1
        assert "轉換" in warnings[0].error_message

    def test_account_not_found(self, sample_accounts, sample_mappings):
        """科目不存在 → CRITICAL"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "9999未知科目", "", "測試", 1000, None),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        criticals = [e for e in errors if e.severity == "CRITICAL"]
        assert any(e.error_type == "科目不存在" for e in criticals)

    def test_date_inheritance(self, sample_accounts, sample_mappings):
        """日期繼承：無日期的列沿用前一列日期"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "1111現金", "", "摘要1", 30000, None),
            RawJournalRow(6, None, "", "", "4111銷貨收入", "摘要2", None, 30000),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        assert len(entries) == 2
        assert entries[0].date == date(2025, 1, 5)
        assert entries[1].date == date(2025, 1, 5)  # 繼承

    def test_debit_and_credit_entry(self, sample_accounts, sample_mappings):
        """借方與貸方分別建立分錄"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "1111現金", "", "收入", 30000, None),
            RawJournalRow(6, None, "", "", "4111銷貨收入", "收入", None, 30000),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        assert entries[0].side == "借"
        assert entries[0].debit_amount == 30000
        assert entries[0].credit_amount == 0
        assert entries[1].side == "貸"
        assert entries[1].debit_amount == 0
        assert entries[1].credit_amount == 30000

    def test_invalid_date(self, sample_accounts, sample_mappings):
        """無效日期 → CRITICAL"""
        raw = [
            RawJournalRow(5, "999/99/99", "", "1111現金", "", "測試", 1000, None),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        criticals = [e for e in errors if e.severity == "CRITICAL" and e.error_type == "日期錯誤"]
        assert len(criticals) == 1

    def test_invalid_amount(self, sample_accounts, sample_mappings):
        """無效金額 → CRITICAL"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "1111現金", "", "測試", "abc", None),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        criticals = [e for e in errors if e.error_type == "金額格式錯誤"]
        assert len(criticals) == 1

    def test_empty_rows_no_crash(self, sample_accounts, sample_mappings):
        """空的原始列清單不應當機"""
        entries, errors = map_entries([], sample_accounts, sample_mappings)
        assert entries == []
        assert errors == []

    def test_mapping_name_part_match(self, sample_accounts, sample_mappings):
        """名稱部分匹配對照表（例如 '薪資' → 8110）"""
        raw = [
            RawJournalRow(5, "114/01/05", "", "薪資", "", "測試", 10000, None),
        ]
        entries, errors = map_entries(raw, sample_accounts, sample_mappings)
        assert len(entries) == 1
        assert entries[0].account_code == "8110"
