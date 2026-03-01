"""共用 pytest fixtures — 產生測試用資料"""

import pytest
from datetime import date
from pathlib import Path

import openpyxl

from src.models import (
    AccountMaster, OpeningBalance, RawJournalRow,
    JournalEntry, Voucher, AccountLedger, LedgerEntry,
    AccountBalance, ValidationError,
)


# ============================================================
# 科目主檔 fixtures
# ============================================================

@pytest.fixture
def sample_accounts() -> dict[str, AccountMaster]:
    """最小可用的科目主檔"""
    return {
        "1111": AccountMaster("1111", "現金", "資產", "借", 10),
        "1131": AccountMaster("1131", "應收帳款", "資產", "借", 20),
        "1432": AccountMaster("1432", "累計折舊-房屋", "資產", "貸", 30),
        "2111": AccountMaster("2111", "應付帳款", "負債", "貸", 40),
        "2171": AccountMaster("2171", "應付薪資", "負債", "貸", 50),
        "3111": AccountMaster("3111", "資本", "權益", "貸", 60),
        "4111": AccountMaster("4111", "銷貨收入", "收入", "貸", 70),
        "5111": AccountMaster("5111", "銷貨成本", "費用", "借", 80),
        "8110": AccountMaster("8110", "薪資支出", "費用", "借", 90),
        "8120": AccountMaster("8120", "租金支出", "費用", "借", 100),
    }


@pytest.fixture
def sample_mappings() -> dict[str, str]:
    """科目對照表"""
    return {
        "現金": "1111",
        "應收帳款": "1131",
        "薪資支出": "8110",
        "租金費用": "8120",        # 常見不一致名稱
        "薪資": "8110",
    }


@pytest.fixture
def sample_opening_balances() -> dict[str, OpeningBalance]:
    """期初餘額"""
    return {
        "1111": OpeningBalance("1111", "現金", 500000.0, "借"),
        "1131": OpeningBalance("1131", "應收帳款", 200000.0, "借"),
        "2111": OpeningBalance("2111", "應付帳款", 100000.0, "貸"),
        "3111": OpeningBalance("3111", "資本", 600000.0, "貸"),
    }


# ============================================================
# 日記帳原始列 fixtures
# ============================================================

@pytest.fixture
def sample_raw_rows() -> list[RawJournalRow]:
    """基本的日記帳原始列"""
    return [
        RawJournalRow(5, "114/01/05", "", "1111現金", "", "收到貨款", 30000, None),
        RawJournalRow(6, None, "", "", "4111銷貨收入", "收到貨款", None, 30000),
        RawJournalRow(8, "114/01/10", "", "8110薪資支出", "", "1月薪資", 50000, None),
        RawJournalRow(9, None, "", "", "1111現金", "1月薪資", None, 50000),
    ]


# ============================================================
# 標準分錄 fixtures
# ============================================================

@pytest.fixture
def sample_entries() -> list[JournalEntry]:
    """對照後的標準分錄"""
    return [
        JournalEntry(5, date(2025, 1, 5), "", "1111", "現金", "收到貨款", 30000, 0, "借"),
        JournalEntry(6, date(2025, 1, 5), "", "4111", "銷貨收入", "收到貨款", 0, 30000, "貸"),
        JournalEntry(8, date(2025, 1, 10), "", "8110", "薪資支出", "1月薪資", 50000, 0, "借"),
        JournalEntry(9, date(2025, 1, 10), "", "1111", "現金", "1月薪資", 0, 50000, "貸"),
    ]


@pytest.fixture
def sample_vouchers(sample_entries) -> list[Voucher]:
    """分組後的傳票"""
    return [
        Voucher(date=date(2025, 1, 5), voucher_no="", entries=sample_entries[:2]),
        Voucher(date=date(2025, 1, 10), voucher_no="", entries=sample_entries[2:]),
    ]


# ============================================================
# Excel 測試檔案 fixtures
# ============================================================

@pytest.fixture
def config_xlsx(tmp_path) -> Path:
    """建立測試用 系統設定檔.xlsx"""
    wb = openpyxl.Workbook()

    # --- 科目主檔 ---
    ws1 = wb.active
    ws1.title = "科目主檔"
    ws1.append(["科目代碼", "科目名稱", "類別", "正常餘額", "排序"])
    ws1.append(["1111", "現金", "資產", "借", 10])
    ws1.append(["1131", "應收帳款", "資產", "借", 20])
    ws1.append(["2111", "應付帳款", "負債", "貸", 40])
    ws1.append(["3111", "資本", "權益", "貸", 60])
    ws1.append(["4111", "銷貨收入", "收入", "貸", 70])
    ws1.append(["8110", "薪資支出", "費用", "借", 90])

    # --- 科目對照表 ---
    ws2 = wb.create_sheet(title="科目對照表")
    ws2.append(["原始名稱", "標準代碼"])
    ws2.append(["現金", "1111"])
    ws2.append(["薪資", "8110"])

    # --- 期初餘額 ---
    ws3 = wb.create_sheet(title="期初餘額")
    ws3.append(["科目代碼", "科目名稱", "金額", "借貸"])
    ws3.append(["1111", "現金", 500000, "借"])
    ws3.append(["2111", "應付帳款", 100000, "貸"])
    ws3.append(["3111", "資本", 400000, "貸"])

    path = tmp_path / "系統設定檔.xlsx"
    wb.save(str(path))
    wb.close()
    return path


@pytest.fixture
def journal_xlsx(tmp_path) -> Path:
    """建立測試用日記帳 xlsx"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "日記帳"

    # Row 1: 公司名稱
    ws.cell(1, 1, "測試公司")
    # Row 2: 標題
    ws.cell(2, 1, "日記帳")
    # Row 3: 期間
    ws.cell(3, 1, "114年1月1日 至 114年12月31日")
    # Row 4: 表頭
    ws.cell(4, 1, "日期")
    ws.cell(4, 3, "傳票號碼")
    ws.cell(4, 5, "借方科目")
    ws.cell(4, 6, "貸方科目")
    ws.cell(4, 8, "摘要")
    ws.cell(4, 10, "借方金額")
    ws.cell(4, 12, "貸方金額")

    # Row 5-6: 傳票一
    ws.cell(5, 1, "114/01/05")    # A5 = 日期
    ws.cell(5, 5, "1111現金")     # E5 = 借方科目
    ws.cell(5, 8, "收到貨款")     # H5 = 摘要
    ws.cell(5, 10, 30000)         # J5 = 借方金額
    ws.cell(6, 6, "4111銷貨收入") # F6 = 貸方科目
    ws.cell(6, 8, "收到貨款")
    ws.cell(6, 12, 30000)         # L6 = 貸方金額

    # Row 8-9: 傳票二
    ws.cell(8, 1, "114/01/10")
    ws.cell(8, 5, "8110薪資支出")
    ws.cell(8, 8, "1月薪資")
    ws.cell(8, 10, 50000)
    ws.cell(9, 6, "1111現金")
    ws.cell(9, 8, "1月薪資")
    ws.cell(9, 12, 50000)

    path = tmp_path / "帳務資料.xlsx"
    wb.save(str(path))
    wb.close()
    return path
