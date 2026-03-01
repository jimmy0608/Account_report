"""金額格式化工具"""


def parse_amount(value) -> float | None:
    """
    將各種金額格式轉為 float。
    支援：int, float, "1,234", "(500)" → -500
    回傳 None 表示無法解析。
    """
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    # 去除千分位逗號與空白
    text = text.replace(',', '').replace(' ', '').replace('，', '')

    # 括號表示負數：(123) → -123
    if text.startswith('(') and text.endswith(')'):
        text = '-' + text[1:-1]

    try:
        return float(text)
    except ValueError:
        return None


def safe_amount(value) -> float:
    """同 parse_amount，但無法解析時回傳 0.0"""
    result = parse_amount(value)
    return result if result is not None else 0.0


def format_amount(value: float) -> str:
    """格式化為千分位整數字串"""
    if value == 0:
        return "0"
    return f"{value:,.0f}"
