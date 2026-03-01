"""傳票分組 — 依日期邊界將分錄歸組"""

from ..models import JournalEntry, Voucher


def group_vouchers(entries: list[JournalEntry]) -> list[Voucher]:
    """
    將分錄依傳票分組。
    規則：
      - 有日期的分錄 → 新傳票開始
      - 無日期的分錄 → 歸入前一張傳票
    回傳按日期排序的傳票清單。
    """
    if not entries:
        return []

    vouchers: list[Voucher] = []
    current: Voucher | None = None

    for entry in entries:
        # 有日期 → 新傳票
        if entry.date is not None and (
            current is None or entry.date != current.date
            or _is_new_voucher_row(entry, entries)
        ):
            # 檢查是否與前一筆同日期但屬於不同原始傳票
            if _should_start_new(entry, current, entries):
                current = Voucher(
                    date=entry.date,
                    voucher_no=entry.voucher_no,
                )
                vouchers.append(current)

        if current is None:
            current = Voucher(date=entry.date, voucher_no=entry.voucher_no)
            vouchers.append(current)

        current.entries.append(entry)

    return vouchers


def _should_start_new(
    entry: JournalEntry,
    current: Voucher | None,
    entries: list[JournalEntry],
) -> bool:
    """判斷是否應開始新傳票"""
    if current is None:
        return True

    # 原始列中，有日期值的列代表新傳票
    # 在 map_entries 中，date 是繼承的，所以我們用 row_number 邏輯判斷
    # 真正的判斷在 entries 的結構中：
    # - 如果 entry 在原始 raw 中有日期 → 新傳票
    # 這裡簡化為：如果日期或傳票號碼不同就是新傳票
    if entry.date != current.date:
        return True
    if entry.voucher_no and entry.voucher_no != current.voucher_no:
        return True

    return False


def _is_new_voucher_row(entry: JournalEntry, entries: list[JournalEntry]) -> bool:
    """在同一日期下是否為新傳票起始"""
    idx = entries.index(entry)
    if idx == 0:
        return True
    prev = entries[idx - 1]
    # 如果前一筆有不同的日期或傳票號碼
    if prev.date != entry.date:
        return True
    if entry.voucher_no and entry.voucher_no != prev.voucher_no:
        return True
    return False


def group_vouchers_by_date(entries: list[JournalEntry]) -> list[Voucher]:
    """
    簡化版：用原始日記帳結構分組。
    以「有原始日期值」的列作為傳票邊界。
    此方法需要 entries 保留原始行順序。

    判斷新傳票的條件（滿足其一即開始新傳票）：
      1. 第一筆分錄
      2. 該分錄在原始日記帳中有日期值（has_original_date=True）
      3. 與前一筆列號不連續（間隔 > 2）且有日期
      4. 傳票號碼改變
    """
    if not entries:
        return []

    vouchers: list[Voucher] = []
    current: Voucher | None = None
    prev_row = -1

    for entry in entries:
        # 判斷是否為新傳票
        is_new = (
            current is None
            or entry.has_original_date
            or (entry.row_number > prev_row + 2 and entry.date is not None)
            or (entry.voucher_no and current.voucher_no
                and entry.voucher_no != current.voucher_no)
        )

        if is_new:
            current = Voucher(
                date=entry.date,
                voucher_no=entry.voucher_no,
            )
            vouchers.append(current)

        current.entries.append(entry)
        prev_row = entry.row_number

    return vouchers
