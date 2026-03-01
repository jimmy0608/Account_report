"""資料驗證 — 四大檢查"""

from ..models import Voucher, JournalEntry, AccountMaster, ValidationError


def validate_vouchers(
    vouchers: list[Voucher],
    accounts: dict[str, AccountMaster],
) -> list[ValidationError]:
    """
    驗證所有傳票，回傳錯誤清單。
    檢查項目：借貸平衡、日期有效、科目存在、金額有效。
    （科目存在與金額格式已在 account_mapper 中檢查，此處主要做借貸平衡）
    """
    errors: list[ValidationError] = []

    for voucher in vouchers:
        if not voucher.entries:
            continue

        # 1. 借貸平衡檢查
        if not voucher.is_balanced:
            diff = voucher.debit_total - voucher.credit_total
            errors.append(ValidationError(
                row_number=voucher.row_range,
                date_value=_format_date(voucher.date),
                account_value="—",
                summary_value="—",
                error_type="借貸不平",
                error_message=(
                    f"傳票借方合計 {voucher.debit_total:,.0f} ≠ "
                    f"貸方合計 {voucher.credit_total:,.0f}，"
                    f"差額 {abs(diff):,.0f}"
                ),
                severity="CRITICAL",
            ))

        # 2. 日期有效性（每筆分錄）
        for entry in voucher.entries:
            if entry.date is None:
                errors.append(ValidationError(
                    row_number=str(entry.row_number),
                    date_value="（空白）",
                    account_value=f"{entry.account_code}{entry.account_name}",
                    summary_value=entry.summary,
                    error_type="日期錯誤",
                    error_message="無法判斷該筆分錄的日期",
                    severity="CRITICAL",
                ))

        # 3. 空白摘要警告
        for entry in voucher.entries:
            if not entry.summary.strip():
                errors.append(ValidationError(
                    row_number=str(entry.row_number),
                    date_value=_format_date(entry.date),
                    account_value=f"{entry.account_code}{entry.account_name}",
                    summary_value="（空白）",
                    error_type="空白摘要",
                    error_message="此筆分錄的摘要為空白",
                    severity="WARNING",
                ))

    return errors


def has_critical_errors(errors: list[ValidationError]) -> bool:
    """是否有重大錯誤"""
    return any(e.severity == "CRITICAL" for e in errors)


def _format_date(d) -> str:
    if d is None:
        return ""
    from ..utils.date_utils import format_roc_date
    return format_roc_date(d)
