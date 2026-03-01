"""
小企業簡易帳務報表工具 — 主程式進入點

用法：
  python -m src.main [日記帳路徑] [設定檔路徑]
  AccountingBook.exe [日記帳路徑] [設定檔路徑]
"""

import sys
import traceback
from datetime import datetime
from pathlib import Path

from .config import resolve_paths, PANEL_SHEET_NAME, PANEL_STATUS_CELL
from .reader.config_reader import load_config
from .reader.journal_reader import read_journal
from .processor.account_mapper import map_entries
from .processor.voucher_grouper import group_vouchers_by_date
from .processor.validator import validate_vouchers, has_critical_errors
from .processor.ledger_builder import build_ledger
from .processor.balance_calc import calculate_balances
from .report.writer import write_full_output, write_error_only_output


def main(
    journal_path: str | None = None,
    config_path: str | None = None,
    report_period: str | None = None,
):
    """主流程"""
    print("=" * 60)
    print("  小企業簡易帳務報表工具  v1.0")
    print("=" * 60)

    # 1. 解析路徑
    j_path, c_path, _ = resolve_paths(_arg_or_none(journal_path), _arg_or_none(config_path))
    print(f"\n📄 日記帳：{j_path}")
    print(f"📄 設定檔：{c_path}")

    # 檢查檔案存在
    if not j_path.exists():
        _fail(f"找不到日記帳檔案：{j_path}")
        return 1
    if not c_path.exists():
        _fail(f"找不到設定檔：{c_path}")
        return 1

    # 2. 讀取設定檔
    print("\n⏳ 讀取設定檔...")
    try:
        accounts, mappings, opening_balances = load_config(c_path)
    except Exception as e:
        _fail(f"讀取設定檔失敗：{e}")
        return 1
    print(f"   科目主檔：{len(accounts)} 筆")
    print(f"   科目對照：{len(mappings)} 筆")
    print(f"   期初餘額：{len(opening_balances)} 筆")

    # 3. 讀取日記帳
    print("\n⏳ 讀取日記帳...")
    try:
        company_name, period_info, raw_rows = read_journal(j_path)
    except Exception as e:
        _fail(f"讀取日記帳失敗：{e}")
        return 1
    print(f"   公司名稱：{company_name}")
    print(f"   期間：{period_info}")
    print(f"   原始資料：{len(raw_rows)} 列")

    try:
        o_path, normalized_period = _build_output_path(j_path, company_name, report_period)
    except ValueError as e:
        _fail(str(e))
        return 1
    print(f"📄 輸出檔：{o_path}")

    # 4. 科目對照 & 轉換
    print("\n⏳ 科目對照與轉換...")
    entries, mapper_errors = map_entries(raw_rows, accounts, mappings)
    print(f"   標準化分錄：{len(entries)} 筆")
    if mapper_errors:
        print(f"   對照階段問題：{len(mapper_errors)} 筆")

    # 5. 傳票分組
    print("\n⏳ 傳票分組...")
    vouchers = group_vouchers_by_date(entries)
    print(f"   傳票數：{len(vouchers)} 張")

    # 6. 資料驗證
    print("\n⏳ 資料驗證...")
    validate_errors = validate_vouchers(vouchers, accounts)
    all_errors = mapper_errors + validate_errors
    critical = has_critical_errors(all_errors)

    critical_count = sum(1 for e in all_errors if e.severity == "CRITICAL")
    warning_count = sum(1 for e in all_errors if e.severity == "WARNING")
    print(f"   🔴 重大錯誤：{critical_count} 筆")
    print(f"   🟡 警告：{warning_count} 筆")

    # 7. 產生報表
    if critical:
        print("\n❌ 有重大錯誤，僅產出錯誤清單 + 日記帳整理")
        write_error_only_output(o_path, company_name, period_info, entries, all_errors)
    else:
        print("\n⏳ 產生分類帳...")
        ledgers = build_ledger(entries, accounts, opening_balances)
        print(f"   科目數：{len(ledgers)} 個")

        print("⏳ 計算科目餘額...")
        balances = calculate_balances(ledgers)

        print("⏳ 寫入報表...")
        write_full_output(
            o_path, company_name, period_info,
            entries, ledgers, balances, all_errors,
        )

    print(f"\n✅ 完成！報表已輸出至：{o_path}")

    # 8. 嘗試回寫狀態到操作面板
    _try_write_status(j_path, len(entries), len(all_errors), critical, o_path.name)

    # 摘要
    print("\n" + "=" * 60)
    if critical:
        print(f"  ❌ 有 {critical_count} 筆重大錯誤，請查看錯誤清單後修正")
    else:
        print(f"  ✅ 匯入 {len(entries)} 筆，錯誤 {len(all_errors)} 筆")
        print(f"  📊 已產生完整報表（7 個工作表）")
    print("=" * 60)
    return 0


def _fail(msg: str):
    """輸出錯誤訊息"""
    print(f"\n❌ 錯誤：{msg}")
    print("請確認檔案路徑與格式後重試。")


def _try_write_status(
    journal_path: Path,
    entry_count: int,
    error_count: int,
    has_critical: bool,
    output_filename: str,
):
    """嘗試回寫執行狀態到操作面板（失敗不影響主流程）"""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(journal_path))
        if PANEL_SHEET_NAME in wb.sheetnames:
            ws = wb[PANEL_SHEET_NAME]
            now = datetime.now().strftime('%Y/%m/%d %H:%M')
            if has_critical:
                status = f"❌ {now} 有重大錯誤，請查看錯誤清單"
            else:
                status = (
                    f"✅ {now} 執行成功\n"
                    f"　 匯入 {entry_count} 筆，錯誤 {error_count} 筆\n"
                    f"　 已產生：{output_filename}"
                )
            ws[PANEL_STATUS_CELL] = status
            wb.save(str(journal_path))
            print("\n📝 已更新操作面板狀態")
        wb.close()
    except Exception:
        # 檔案可能被開啟中，忽略
        pass


def _arg_or_none(value: str | None) -> str | None:
    """將空字串參數視為 None"""
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def _build_output_path(journal_path: Path, company_name: str, report_period: str | None) -> tuple[Path, str]:
    """依公司名稱與年月組合輸出檔名。"""
    normalized_period = _normalize_report_period(report_period)
    safe_company_name = _sanitize_filename_part(company_name or "公司")
    file_stem = f"{safe_company_name}{normalized_period}會計報表"
    output_path = _next_available_output_path(journal_path.parent, file_stem)
    return output_path, normalized_period


def _next_available_output_path(output_dir: Path, base_stem: str) -> Path:
    """若檔名已存在，自動加流水號 _01、_02 ..."""
    first_path = output_dir / f"{base_stem}.xlsx"
    if not first_path.exists():
        return first_path

    index = 1
    while True:
        candidate = output_dir / f"{base_stem}_{index:02d}.xlsx"
        if not candidate.exists():
            return candidate
        index += 1


def _normalize_report_period(report_period: str | None) -> str:
    """正規化輸入年月，輸出為民國 yyyMM（例：11501）。"""
    if report_period is None or not str(report_period).strip():
        now = datetime.now()
        return f"{now.year - 1911}{now.month:02d}"

    text = str(report_period).strip()
    for token in ["年", "月", "日", "/", "-", ".", "_", " "]:
        text = text.replace(token, "")

    if not text.isdigit():
        raise ValueError("報表年月格式錯誤，請輸入民國 yyyMM（例：11501）或西元 yyyyMM（例：202601）")

    if len(text) == 4:
        roc_year = int(text[:3])
        month = int(text[3:])
    elif len(text) == 5:
        roc_year = int(text[:3])
        month = int(text[3:])
    elif len(text) == 6:
        year = int(text[:4])
        month = int(text[4:])
        roc_year = year - 1911 if year >= 1912 else year
    else:
        raise ValueError("報表年月長度錯誤，請輸入 4-5 碼（民國 yyyM 或 yyyMM）或 6 碼（西元 yyyyMM）")

    if roc_year <= 0 or month < 1 or month > 12:
        raise ValueError("報表年月數值錯誤，請確認年份與月份（01-12）")

    return f"{roc_year}{month:02d}"


def _sanitize_filename_part(text: str) -> str:
    """移除 Windows 檔名非法字元。"""
    invalid_chars = set('<>:"/\\|?*')
    cleaned = "".join(
        ch for ch in str(text).strip()
        if ch not in invalid_chars and ord(ch) >= 32
    )
    cleaned = cleaned.rstrip(". ")
    return cleaned or "公司"


def _is_period_like(value: str | None) -> bool:
    """判斷字串是否像報表年月輸入。"""
    if value is None:
        return False
    try:
        _normalize_report_period(value)
        return True
    except ValueError:
        return False


def _parse_cli_args(args: list[str]) -> tuple[str | None, str | None, str | None]:
    """解析 CLI 參數，支援舊版與單參數年月模式。"""
    if not args:
        return None, None, None

    if len(args) == 1:
        if _is_period_like(args[0]):
            return None, None, args[0]
        return args[0], None, None

    if len(args) == 2:
        if _arg_or_none(args[0]) is None and _is_period_like(args[1]):
            return None, None, args[1]
        return args[0], args[1], None

    return args[0], args[1], args[2]


if __name__ == "__main__":
    j, c, p = _parse_cli_args(sys.argv[1:])

    try:
        sys.exit(main(j, c, p))
    except Exception as e:
        print(f"\n💥 未預期的錯誤：{e}")
        traceback.print_exc()
        sys.exit(1)
