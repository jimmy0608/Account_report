"""account_parser 單元測試"""

import pytest

from src.utils.account_parser import parse_account_code, infer_account_type


class TestParseAccountCode:
    """parse_account_code 測試"""

    def test_standard_code_name(self):
        code, name = parse_account_code("8110薪資支出")
        assert code == "8110"
        assert name == "薪資支出"

    def test_alphanumeric_code(self):
        code, name = parse_account_code("1199A進項稅額")
        assert code == "1199A"
        assert name == "進項稅額"

    def test_name_only(self):
        code, name = parse_account_code("現金")
        assert code == ""
        assert name == "現金"

    def test_code_only(self):
        code, name = parse_account_code("1111")
        assert code == "1111"
        assert name == ""

    def test_empty_string(self):
        code, name = parse_account_code("")
        assert code == ""
        assert name == ""

    def test_none_value(self):
        code, name = parse_account_code(None)
        assert code == ""
        assert name == ""

    def test_with_spaces(self):
        code, name = parse_account_code("  8110薪資支出  ")
        assert code == "8110"
        assert name == "薪資支出"

    def test_four_digit_code(self):
        code, name = parse_account_code("4111銷貨收入")
        assert code == "4111"
        assert name == "銷貨收入"

    def test_long_name(self):
        code, name = parse_account_code("1432累計折舊-房屋及建築")
        assert code == "1432"
        assert name == "累計折舊-房屋及建築"


class TestInferAccountType:
    """infer_account_type 測試"""

    def test_asset(self):
        cat, direction = infer_account_type("1111")
        assert cat == "資產"
        assert direction == "借"

    def test_liability(self):
        cat, direction = infer_account_type("2111")
        assert cat == "負債"
        assert direction == "貸"

    def test_equity(self):
        cat, direction = infer_account_type("3111")
        assert cat == "權益"
        assert direction == "貸"

    def test_revenue(self):
        cat, direction = infer_account_type("4111")
        assert cat == "收入"
        assert direction == "貸"

    def test_expense_5(self):
        cat, direction = infer_account_type("5111")
        assert cat == "費用"
        assert direction == "借"

    def test_expense_8(self):
        cat, direction = infer_account_type("8110")
        assert cat == "費用"
        assert direction == "借"

    def test_unknown_code(self):
        cat, direction = infer_account_type("X999")
        assert cat == "未分類"
        assert direction == "借"

    def test_empty_code(self):
        cat, direction = infer_account_type("")
        assert cat == "未分類"
        assert direction == "借"
