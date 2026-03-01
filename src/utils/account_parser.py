"""科目代碼解析工具"""

import re


def parse_account_code(text: str) -> tuple[str, str]:
    """
    解析「代碼+名稱」格式。
      "8110薪資支出"  → ("8110", "薪資支出")
      "1199A進項稅額" → ("1199A", "進項稅額")
      "現金"          → ("", "現金")
      ""              → ("", "")
    """
    if not text:
        return "", ""
    text = str(text).strip()
    match = re.match(r'^([0-9A-Za-z]+)', text)
    if match:
        code = match.group(1)
        name = text[match.end():].strip()
        return code, name
    return "", text


def infer_account_type(code: str) -> tuple[str, str]:
    """
    依科目代碼首碼推斷 (類別, 正常餘額方向)。
      '1' → ('資產', '借')
      '2' → ('負債', '貸')  ...
    """
    first = code[0] if code else ''
    mapping = {
        '1': ('資產', '借'),
        '2': ('負債', '貸'),
        '3': ('權益', '貸'),
        '4': ('收入', '貸'),
        '5': ('費用', '借'),
        '6': ('費用', '借'),
        '7': ('費用', '借'),
        '8': ('費用', '借'),
        '9': ('費用', '借'),
    }
    return mapping.get(first, ('未分類', '借'))
