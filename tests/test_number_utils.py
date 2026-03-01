"""number_utils 單元測試"""

import pytest

from src.utils.number_utils import parse_amount, safe_amount, format_amount


class TestParseAmount:
    """parse_amount 測試"""

    def test_integer(self):
        assert parse_amount(30000) == 30000.0

    def test_float(self):
        assert parse_amount(123.45) == 123.45

    def test_string_integer(self):
        assert parse_amount("30000") == 30000.0

    def test_string_with_commas(self):
        assert parse_amount("1,234,567") == 1234567.0

    def test_string_with_full_width_comma(self):
        assert parse_amount("1，234") == 1234.0

    def test_parentheses_negative(self):
        assert parse_amount("(500)") == -500.0

    def test_parentheses_with_commas(self):
        assert parse_amount("(1,234)") == -1234.0

    def test_none_returns_none(self):
        assert parse_amount(None) is None

    def test_empty_string_returns_none(self):
        assert parse_amount("") is None

    def test_whitespace_returns_none(self):
        assert parse_amount("  ") is None

    def test_invalid_string_returns_none(self):
        assert parse_amount("abc") is None

    def test_zero(self):
        assert parse_amount(0) == 0.0

    def test_negative_number(self):
        assert parse_amount(-500) == -500.0

    def test_string_with_spaces(self):
        assert parse_amount(" 1 234 ") == 1234.0


class TestSafeAmount:
    """safe_amount 測試"""

    def test_valid_returns_value(self):
        assert safe_amount(30000) == 30000.0

    def test_none_returns_zero(self):
        assert safe_amount(None) == 0.0

    def test_invalid_returns_zero(self):
        assert safe_amount("abc") == 0.0

    def test_empty_returns_zero(self):
        assert safe_amount("") == 0.0


class TestFormatAmount:
    """format_amount 測試"""

    def test_zero(self):
        assert format_amount(0) == "0"

    def test_positive(self):
        assert format_amount(1234567) == "1,234,567"

    def test_negative(self):
        assert format_amount(-500) == "-500"

    def test_large_number(self):
        assert format_amount(10000000) == "10,000,000"

    def test_small_positive(self):
        assert format_amount(42) == "42"

    def test_thousand(self):
        assert format_amount(1000) == "1,000"
