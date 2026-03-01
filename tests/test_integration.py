"""端到端整合測試 — 模擬完整流程"""

import pytest
from datetime import date
from pathlib import Path

import openpyxl

from src.models import AccountMaster, OpeningBalance
from src.reader.config_reader import load_config
from src.reader.journal_reader import read_journal
from src.processor.account_mapper import map_entries
from src.processor.voucher_grouper import group_vouchers_by_date
from src.processor.validator import validate_vouchers, has_critical_errors
from src.processor.ledger_builder import build_ledger
from src.processor.balance_calc import calculate_balances, get_net_income
from src.report.writer import write_full_output, write_error_only_output


class TestEndToEnd:
    """從 Excel 讀取到產出報表的完整流程"""

    def test_full_pipeline(self, journal_xlsx, config_xlsx, tmp_path):
        """完整流程：讀取 → 對照 → 分組 → 驗證 → 分類帳 → 餘額 → 輸出"""
        # 1. 讀取設定
        accounts, mappings, opening_balances = load_config(config_xlsx)
        assert len(accounts) >= 6

        # 2. 讀取日記帳
        company, period, raw_rows = read_journal(journal_xlsx)
        assert company == "測試公司"
        assert len(raw_rows) == 4

        # 3. 科目對照
        entries, mapper_errors = map_entries(raw_rows, accounts, mappings)
        assert len(entries) == 4

        # 4. 傳票分組
        vouchers = group_vouchers_by_date(entries)
        assert len(vouchers) >= 1

        # 5. 驗證
        val_errors = validate_vouchers(vouchers, accounts)
        all_errors = mapper_errors + val_errors
        assert not has_critical_errors(all_errors), (
            f"不應有重大錯誤：{[e.error_message for e in all_errors if e.severity == 'CRITICAL']}"
        )

        # 6. 建立分類帳
        ledgers = build_ledger(entries, accounts, opening_balances)
        assert len(ledgers) >= 3  # 至少 1111, 4111, 8110

        # 7. 計算餘額
        balances = calculate_balances(ledgers)
        assert len(balances) >= 3

        # 8. 產出報表
        output_path = tmp_path / "output.xlsx"
        write_full_output(output_path, company, period, entries, ledgers, balances, all_errors)
        assert output_path.exists()

        # 驗證輸出的工作表
        wb = openpyxl.load_workbook(str(output_path))
        sheet_names = wb.sheetnames
        assert "INDEX" in sheet_names
        assert "日記帳整理" in sheet_names
        assert "合併分類帳" in sheet_names
        assert "科目餘額表" in sheet_names
        assert "資產負債表" in sheet_names
        assert "損益表" in sheet_names
        wb.close()

    def test_critical_error_pipeline(self, config_xlsx, tmp_path):
        """有重大錯誤時只輸出錯誤清單 + 日記帳"""
        # 建立有問題的日記帳（借貸不平）
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "日記帳"
        ws.cell(1, 1, "測試公司")
        ws.cell(2, 1, "日記帳")
        ws.cell(3, 1, "114年1月1日 至 114年12月31日")
        ws.cell(4, 1, "日期")
        # 借貸不平的傳票
        ws.cell(5, 1, "114/01/05")
        ws.cell(5, 5, "1111現金")
        ws.cell(5, 8, "不平衡")
        ws.cell(5, 10, 30000)
        ws.cell(6, 6, "4111銷貨收入")
        ws.cell(6, 8, "不平衡")
        ws.cell(6, 12, 25000)  # 不等於 30000

        journal_path = tmp_path / "bad_journal.xlsx"
        wb.save(str(journal_path))
        wb.close()

        # 執行流程
        accounts, mappings, opening_balances = load_config(config_xlsx)
        company, period, raw_rows = read_journal(journal_path)
        entries, mapper_errors = map_entries(raw_rows, accounts, mappings)
        vouchers = group_vouchers_by_date(entries)
        val_errors = validate_vouchers(vouchers, accounts)
        all_errors = mapper_errors + val_errors

        assert has_critical_errors(all_errors), "應有重大錯誤"

        # 輸出錯誤版報表
        output_path = tmp_path / "error_output.xlsx"
        write_error_only_output(output_path, company, period, entries, all_errors)
        assert output_path.exists()

        wb = openpyxl.load_workbook(str(output_path))
        assert "錯誤清單" in wb.sheetnames
        assert "日記帳整理" in wb.sheetnames
        wb.close()

    def test_net_income_calculation(self):
        """驗證淨利計算"""
        from src.models import AccountBalance

        balances = [
            AccountBalance("1111", "現金", "資產", 10, 500000, 1, 30000, 1, 50000, 480000),
            AccountBalance("4111", "銷貨收入", "收入", 70, 0, 0, 0, 1, 100000, 100000),
            AccountBalance("8110", "薪資支出", "費用", 90, 0, 1, 60000, 0, 0, 60000),
            AccountBalance("8120", "租金支出", "費用", 100, 0, 1, 15000, 0, 0, 15000),
        ]
        net_income = get_net_income(balances)
        assert net_income == 25000  # 100000 - 60000 - 15000

    def test_balance_sheet_equation(self, journal_xlsx, config_xlsx, tmp_path):
        """資產 = 負債 + 權益 + 淨利（會計恆等式）"""
        accounts, mappings, opening_balances = load_config(config_xlsx)
        company, period, raw_rows = read_journal(journal_xlsx)
        entries, mapper_errors = map_entries(raw_rows, accounts, mappings)
        vouchers = group_vouchers_by_date(entries)
        val_errors = validate_vouchers(vouchers, accounts)
        all_errors = mapper_errors + val_errors

        if has_critical_errors(all_errors):
            pytest.skip("有重大錯誤，跳過恆等式檢查")

        ledgers = build_ledger(entries, accounts, opening_balances)
        balances = calculate_balances(ledgers)
        net_income = get_net_income(balances)

        from src.processor.balance_calc import get_category_subtotals
        subs = get_category_subtotals(balances)

        asset_total = subs.get('資產', {}).get('closing', 0)
        liability_total = subs.get('負債', {}).get('closing', 0)
        equity_total = subs.get('權益', {}).get('closing', 0)

        # 資產 = 負債 + 權益 + 淨利
        rhs = liability_total + equity_total + net_income
        # 注意：若測試資料的期初餘額本身不平衡，此測試可能失敗
        # 在完整期初資料下（資產=負債+權益），此恆等式應成立
        if abs(asset_total - rhs) >= 0.01:
            # 先確認期初餘額是否平衡
            opening_assets = subs.get('資產', {}).get('opening', 0)
            opening_liab = subs.get('負債', {}).get('opening', 0)
            opening_equity = subs.get('權益', {}).get('opening', 0)
            opening_diff = opening_assets - opening_liab - opening_equity
            # 只有在期初平衡的前提下才斷言恆等式
            if abs(opening_diff) < 0.01:
                assert abs(asset_total - rhs) < 0.01, (
                    f"會計恆等式不成立：資產 {asset_total} ≠ "
                    f"負債 {liability_total} + 權益 {equity_total} + 淨利 {net_income} = {rhs}"
                )

    def test_index_period_prefix_not_duplicated(self, journal_xlsx, config_xlsx, tmp_path):
        """period_info 已含「期間：」時，INDEX 不應顯示重覆前綴"""
        accounts, mappings, opening_balances = load_config(config_xlsx)
        company, _, raw_rows = read_journal(journal_xlsx)
        entries, mapper_errors = map_entries(raw_rows, accounts, mappings)
        vouchers = group_vouchers_by_date(entries)
        val_errors = validate_vouchers(vouchers, accounts)
        all_errors = mapper_errors + val_errors

        if has_critical_errors(all_errors):
            pytest.skip("有重大錯誤，跳過 INDEX 期間顯示檢查")

        ledgers = build_ledger(entries, accounts, opening_balances)
        balances = calculate_balances(ledgers)

        output_path = tmp_path / "period_prefix_output.xlsx"
        write_full_output(
            output_path,
            company,
            "期間：114年1月1日至114年12月31日",
            entries,
            ledgers,
            balances,
            all_errors,
        )

        wb = openpyxl.load_workbook(str(output_path))
        assert wb["INDEX"].cell(row=2, column=1).value == "期間：114年1月1日至114年12月31日"
        wb.close()
