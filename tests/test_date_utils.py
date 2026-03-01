"""date_utils 單元測試"""

import pytest
from datetime import date, datetime

from src.utils.date_utils import parse_roc_date, format_roc_date, parse_period_info


class TestParseRocDate:
    """parse_roc_date 測試"""

    def test_standard_format(self):
        assert parse_roc_date("114/01/31") == date(2025, 1, 31)

    def test_short_month_day(self):
        assert parse_roc_date("114/1/5") == date(2025, 1, 5)

    def test_compact_format(self):
        assert parse_roc_date("114/0131") == date(2025, 1, 31)

    def test_two_digit_year(self):
        assert parse_roc_date("99/12/31") == date(2010, 12, 31)

    def test_datetime_object(self):
        dt = datetime(2025, 3, 15, 10, 30)
        assert parse_roc_date(dt) == date(2025, 3, 15)

    def test_date_object(self):
        d = date(2025, 6, 1)
        assert parse_roc_date(d) == date(2025, 6, 1)

    def test_none_returns_none(self):
        assert parse_roc_date(None) is None

    def test_empty_string_returns_none(self):
        assert parse_roc_date("") is None

    def test_whitespace_returns_none(self):
        assert parse_roc_date("   ") is None

    def test_invalid_date_returns_none(self):
        assert parse_roc_date("114/13/01") is None  # 月份 > 12

    def test_invalid_day_returns_none(self):
        assert parse_roc_date("114/02/30") is None  # 2月無30日

    def test_random_string_returns_none(self):
        assert parse_roc_date("abc") is None

    def test_number_input(self):
        # Excel 有時會傳入數字
        assert parse_roc_date(12345) is None

    def test_strips_whitespace(self):
        assert parse_roc_date("  114/01/05  ") == date(2025, 1, 5)


class TestFormatRocDate:
    """format_roc_date 測試"""

    def test_standard(self):
        assert format_roc_date(date(2025, 1, 5)) == "114/01/05"

    def test_two_digit_year(self):
        assert format_roc_date(date(2010, 12, 31)) == "99/12/31"

    def test_padding(self):
        assert format_roc_date(date(2025, 3, 1)) == "114/03/01"


class TestParsePeriodInfo:
    """parse_period_info 測試"""

    def test_standard(self):
        start, end = parse_period_info("114年1月1日 至 114年12月31日")
        assert start == "114/01/01"
        assert end == "114/12/31"

    def test_with_padding(self):
        start, end = parse_period_info("114年01月01日 至 114年12月31日")
        assert start == "114/01/01"
        assert end == "114/12/31"

    def test_empty_string(self):
        start, end = parse_period_info("")
        assert start == ""
        assert end == ""

    def test_unmatched_format(self):
        start, end = parse_period_info("some random text")
        assert start == "some random text"
        assert end == ""
