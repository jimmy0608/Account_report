"""民國年日期工具"""

import re
from datetime import date, datetime


def parse_roc_date(text) -> date | None:
    """
    解析民國年日期，支援多種格式：
      - datetime / date 物件
      - "114/01/31"  "114/1/31"
      - "114/0131"
    回傳 date 或 None（無法解析）
    """
    if isinstance(text, datetime):
        return text.date()
    if isinstance(text, date):
        return text
    if text is None:
        return None

    text = str(text).strip()
    if not text:
        return None

    # 格式 1：114/01/31 or 114/1/31
    m = re.match(r'^(\d{2,3})/(\d{1,2})/(\d{1,2})$', text)
    if m:
        try:
            return date(
                int(m.group(1)) + 1911,
                int(m.group(2)),
                int(m.group(3)),
            )
        except ValueError:
            return None

    # 格式 2：114/0131
    m = re.match(r'^(\d{2,3})/(\d{4})$', text)
    if m:
        md = m.group(2)
        try:
            return date(
                int(m.group(1)) + 1911,
                int(md[:2]),
                int(md[2:]),
            )
        except ValueError:
            return None

    return None


def format_roc_date(d: date) -> str:
    """date → "114/01/31" """
    return f"{d.year - 1911}/{d.month:02d}/{d.day:02d}"


def parse_period_info(text: str) -> tuple[str, str]:
    """
    解析期間字串，如 "114年1月1日 至 114年12月31日"
    回傳 (start_roc, end_roc)
    """
    if not text:
        return "", ""
    m = re.search(
        r'(\d{2,3})年(\d{1,2})月(\d{1,2})日\s*至\s*(\d{2,3})年(\d{1,2})月(\d{1,2})日',
        str(text),
    )
    if m:
        start = f"{m.group(1)}/{int(m.group(2)):02d}/{int(m.group(3)):02d}"
        end = f"{m.group(4)}/{int(m.group(5)):02d}/{int(m.group(6)):02d}"
        return start, end
    return str(text), ""
