"""journal_reader 單元測試 — 使用臨時 Excel 檔案"""

import pytest
from pathlib import Path

from src.reader.journal_reader import read_journal


class TestReadJournal:
    """read_journal 測試"""

    def test_read_basic(self, journal_xlsx):
        """基本讀取"""
        company, period, rows = read_journal(journal_xlsx)
        assert company == "測試公司"
        assert "114" in period
        assert len(rows) >= 4  # 至少 4 筆資料列

    def test_company_name(self, journal_xlsx):
        company, _, _ = read_journal(journal_xlsx)
        assert company == "測試公司"

    def test_period_info(self, journal_xlsx):
        _, period, _ = read_journal(journal_xlsx)
        assert "114" in period

    def test_row_structure(self, journal_xlsx):
        """確認 RawJournalRow 的欄位值"""
        _, _, rows = read_journal(journal_xlsx)
        # 第一列：借方科目
        row1 = rows[0]
        assert row1.row_number == 5
        assert row1.debit_account == "1111現金"
        assert row1.debit_amount == 30000

    def test_credit_entry(self, journal_xlsx):
        """確認貸方分錄"""
        _, _, rows = read_journal(journal_xlsx)
        # 第二列：貸方科目
        row2 = rows[1]
        assert row2.row_number == 6
        assert row2.credit_account == "4111銷貨收入"
        assert row2.credit_amount == 30000

    def test_empty_rows_skipped(self, journal_xlsx):
        """空列應被跳過（Row 7 是空的）"""
        _, _, rows = read_journal(journal_xlsx)
        row_numbers = [r.row_number for r in rows]
        assert 7 not in row_numbers  # Row 7 是空列

    def test_missing_sheet_raises(self, tmp_path):
        """缺少日記帳工作表 → ValueError"""
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "其他"
        path = tmp_path / "no_journal.xlsx"
        wb.save(str(path))
        wb.close()

        with pytest.raises(ValueError, match="日記帳"):
            read_journal(path)

    def test_all_entries_count(self, journal_xlsx):
        """總共應有 4 筆有效資料列"""
        _, _, rows = read_journal(journal_xlsx)
        assert len(rows) == 4
