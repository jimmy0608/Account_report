"""main.py 報表年月解析測試"""

import pytest

from src.main import _normalize_report_period


def test_normalize_report_period_accepts_roc_yyy_m():
    """支援民國 yyyM（例：1153 -> 11503）"""
    assert _normalize_report_period("1153") == "11503"


def test_normalize_report_period_accepts_roc_yyy_mm():
    assert _normalize_report_period("11503") == "11503"


def test_normalize_report_period_accepts_gregorian_yyyymm():
    assert _normalize_report_period("202603") == "11503"


def test_normalize_report_period_rejects_invalid_month():
    with pytest.raises(ValueError):
        _normalize_report_period("11513")
