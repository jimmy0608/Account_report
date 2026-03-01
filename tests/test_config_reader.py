"""config_reader 單元測試 — 使用臨時 Excel 檔案"""

import pytest
from pathlib import Path

from src.reader.config_reader import (
    load_config,
    read_account_master,
    read_account_mapping,
    read_opening_balances,
)


class TestLoadConfig:
    """load_config 整合測試"""

    def test_load_all_three_sheets(self, config_xlsx):
        """成功載入三張工作表"""
        accounts, mappings, balances = load_config(config_xlsx)
        assert len(accounts) >= 6
        assert "1111" in accounts
        assert accounts["1111"].name == "現金"
        assert accounts["1111"].category == "資產"

        assert len(mappings) >= 2
        assert mappings["現金"] == "1111"

        assert len(balances) >= 2
        assert balances["1111"].amount == 500000

    def test_missing_master_sheet(self, tmp_path):
        """缺少科目主檔 → ValueError"""
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "其他"
        path = tmp_path / "bad_config.xlsx"
        wb.save(str(path))
        wb.close()

        with pytest.raises(ValueError, match="科目主檔"):
            load_config(path)

    def test_optional_mapping_sheet(self, tmp_path):
        """科目對照表為選填，缺少時回傳空 dict"""
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "科目主檔"
        ws.append(["科目代碼", "科目名稱", "類別", "正常餘額", "排序"])
        ws.append(["1111", "現金", "資產", "借", 10])
        path = tmp_path / "config_no_mapping.xlsx"
        wb.save(str(path))
        wb.close()

        accounts, mappings, balances = load_config(path)
        assert len(accounts) == 1
        assert mappings == {}
        assert balances == {}


class TestReadAccountMaster:
    """read_account_master 測試"""

    def test_auto_infer_category(self, tmp_path):
        """未填類別時自動推斷"""
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["科目代碼", "科目名稱", "類別", "正常餘額", "排序"])
        ws.append(["1111", "現金", "", "", 10])  # 類別與餘額方向為空

        accounts = read_account_master(ws)
        assert accounts["1111"].category == "資產"
        assert accounts["1111"].normal_balance == "借"

    def test_skip_empty_rows(self, tmp_path):
        """跳過空列"""
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["科目代碼", "科目名稱", "類別", "正常餘額", "排序"])
        ws.append(["1111", "現金", "資產", "借", 10])
        ws.append([None, None, None, None, None])
        ws.append(["2111", "應付帳款", "負債", "貸", 40])

        accounts = read_account_master(ws)
        assert len(accounts) == 2


class TestReadOpeningBalances:
    """read_opening_balances 測試"""

    def test_parse_amounts(self, tmp_path):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["科目代碼", "科目名稱", "金額", "借貸"])
        ws.append(["1111", "現金", 500000, "借"])
        ws.append(["2111", "應付帳款", 100000, "貸"])

        balances = read_opening_balances(ws)
        assert balances["1111"].amount == 500000
        assert balances["1111"].direction == "借"
        assert balances["2111"].amount == 100000
        assert balances["2111"].direction == "貸"

    def test_none_amount_defaults_zero(self, tmp_path):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["科目代碼", "科目名稱", "金額", "借貸"])
        ws.append(["1111", "現金", None, "借"])

        balances = read_opening_balances(ws)
        assert balances["1111"].amount == 0.0
