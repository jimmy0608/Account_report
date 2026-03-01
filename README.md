# 📘 小企業簡易帳務報表工具（AccountingBook）

> **版本**：v1.0.0  
> **最後更新**：2026/03/01  
> **技術棧**：Python 3.12 + openpyxl  
> **架構**：Excel → Python（.venv / bat / 可選 exe）→ Excel（純 Excel 介面，無 GUI）

---

## 📋 專案簡介

本工具專為小企業帳務人員設計，使用者只需維護 **Excel 日記帳**及**設定檔**，按下 Excel 中的按鈕即可自動產出完整的會計報表，包含：

- ✅ INDEX 科目索引（含超連結）
- ✅ 日記帳整理（標準化排版）
- ✅ 合併分類帳（依科目垂直排列）
- ✅ 科目餘額表（期初 / 本期 / 期末）
- ✅ 資產負債表（左右並列格式）
- ✅ 損益表
- ✅ 錯誤清單（含修正建議）

---

## 🏗️ 建置環境

### 系統需求

| 項目 | 最低需求 |
|------|---------|
| 作業系統 | Windows 10 以上 |
| Python | 3.12 以上 |
| 磁碟空間 | 150 MB（含 `.venv`） |
| Microsoft Excel | 2016 以上（使用者端開啟報表用） |

### 步驟一：取得原始碼

```bash
# 將專案複製到本機
git clone <repository_url>
cd 會計帳作業
```

若不使用 Git，直接將整個資料夾複製到目標路徑即可（例如 `D:\JIMMY\會計帳作業`）。

### 方式 A（推薦）：一鍵安裝

專案根目錄已提供 `安裝程式.bat`，可自動完成：

1. 建立 `.venv`
2. 升級 `pip`
3. 依 `requirements.txt` 安裝套件
4. 若缺少 `系統設定檔.xlsx`，自動建立範本

```bat
安裝程式.bat
```

### 方式 B：手動安裝

#### 步驟二：建立 Python 虛擬環境

```bash
# 建立虛擬環境
python -m venv .venv

# 啟用虛擬環境（Windows PowerShell）
.\.venv\Scripts\Activate.ps1

# 啟用虛擬環境（Windows CMD）
.\.venv\Scripts\activate.bat
```

#### 步驟三：安裝相依套件

```bash
pip install -r requirements.txt
```

#### 步驟四：產生設定檔範本

```bash
python scripts\create_config_template.py
```

此步驟會在專案根目錄產出 `系統設定檔.xlsx`，內含預設的科目主檔、科目對照表及期初餘額。

#### 步驟五：執行測試

```bash
python -m pytest tests\ -v
```

預期結果：全部測試通過（測試數量依版本可能調整）。

---

## 🚀 執行方式

### 方式零：安裝後直接執行（最簡單）

```bat
執行報表.bat
```

### 方式一：直接用 Python 執行

```bash
# 使用預設路徑（帳務資料.xlsx + 系統設定檔.xlsx，放在同目錄）
python -m src.main

# 指定路徑
python -m src.main "D:\帳務\帳務資料.xlsx" "D:\帳務\系統設定檔.xlsx"

# 指定報表年月（民國 yyyMM 或西元 yyyyMM）
python -m src.main "" "" "11501"

# 若同年月檔名已存在，會自動改為：<公司名稱><年月>會計報表_01.xlsx、_02.xlsx ...
```

### 方式二：打包為 exe

```bash
pyinstaller --onefile --name AccountingBook src\main.py
```

打包完成後，`dist\AccountingBook.exe` 即可獨立執行，不需安裝 Python。

### 方式三：Excel 一鍵觸發（正式使用方式）

開啟 `操作面板.xlsm` 點擊「產生報表」按鈕即可。

- 優先使用 `.venv\Scripts\python.exe -m src.main`
- 若找不到 `.venv`，會退回呼叫 `執行報表.bat`

> 輸出檔名規則：`<公司名稱><年月>會計報表.xlsx`。
> 若同名已存在，會自動產生 `_01`、`_02`…，不會覆蓋既有報表。

若需要純 exe 觸發，也可在 VBA 中自行指定：

```vba
Sub 產生報表()
    Dim exePath As String
    exePath = ThisWorkbook.Path & "\AccountingBook.exe"
    exePath = exePath & " """ & ThisWorkbook.FullName & """"
    Shell exePath, vbNormalFocus
End Sub
```

### 常見問題：顯示「報表產生完成」但找不到檔案

請依序檢查：

1. **同年月會自動流水號**：若同名檔已存在，會改存為 `_01`、`_02`…，請搜尋 `*會計報表*.xlsx`。
2. **確認操作面板版本**：請使用最新版 `操作面板.xlsm`（或 `操作面板_更新版.xlsm`），舊版巨集可能誤判成功。
3. **直接跑批次檔比對**：在專案根目錄執行 `執行報表.bat 11503 --no-pause`，應顯示「完成！報表已輸出至：...」。
4. **看輸出路徑文字**：以終端機最後一行顯示的完整路徑為準，不要只看固定檔名。
5. **檔案被開啟鎖定**：若目標 xlsx 正開啟中，請先關閉後重跑。

若仍異常，請提供：

- 你按鈕輸入的年月（例如 `11503`）
- 專案資料夾內 `*會計報表*.xlsx` 的檔名清單
- 手動執行 `執行報表.bat 11503 --no-pause` 的完整輸出

---

## 📁 專案結構

```
會計帳作業/
├── README.md                       ← 本文件
├── pyproject.toml                  ← 專案設定
├── requirements.txt                ← Python 套件清單
├── 安裝程式.bat                    ← 一鍵安裝（建議）
├── 執行報表.bat                    ← 一鍵執行
│
├── 帳務資料.xlsx                    ← 【使用者維護】日記帳
├── 系統設定檔.xlsx              ← 【使用者維護】科目主檔 / 對照表 / 期初餘額
├── <公司名稱><年月>會計報表.xlsx   ← 【程式產出】報表結果
├── <公司名稱><年月>會計報表_01.xlsx ← 同名自動流水號，不覆蓋舊檔
│
├── docs/                           ← 📚 文件
│   ├── 使用者操作手冊.md            ← 操作步驟圖文說明
│   └── 維護手冊.md                 ← 開發者維護指南
│
├── scripts/                        ← 輔助腳本
│   └── create_config_template.py   ← 產生 系統設定檔.xlsx 範本
│
├── src/                            ← 原始碼
│   ├── __init__.py
│   ├── __main__.py                 ← python -m src 進入點
│   ├── main.py                     ← 主流程控制
│   ├── config.py                   ← 路徑、常數、欄位對應
│   ├── models.py                   ← 資料結構定義
│   ├── reader/                     ← 讀取模組
│   │   ├── config_reader.py        ←   讀取 系統設定檔.xlsx
│   │   └── journal_reader.py       ←   讀取帳務資料.xlsx 日記帳
│   ├── processor/                  ← 處理模組
│   │   ├── account_mapper.py       ←   科目對照與標準化
│   │   ├── voucher_grouper.py      ←   傳票分組
│   │   ├── validator.py            ←   資料驗證
│   │   ├── ledger_builder.py       ←   分類帳產生
│   │   └── balance_calc.py         ←   科目餘額計算
│   ├── report/                     ← 報表產出模組
│   │   ├── excel_styles.py         ←   共用樣式定義
│   │   ├── writer.py               ←   報表輸出總控
│   │   ├── index_sheet.py          ←   INDEX 工作表
│   │   ├── journal_sheet.py        ←   日記帳整理
│   │   ├── ledger_sheet.py         ←   合併分類帳
│   │   ├── trial_balance_sheet.py  ←   科目餘額表
│   │   ├── balance_sheet.py        ←   資產負債表
│   │   ├── income_sheet.py         ←   損益表
│   │   └── error_sheet.py          ←   錯誤清單
│   └── utils/                      ← 工具模組
│       ├── date_utils.py           ←   民國年日期工具
│       ├── number_utils.py         ←   金額格式化工具
│       └── account_parser.py       ←   科目代碼解析
│
└── tests/                          ← 測試碼（pytest）
    ├── conftest.py                 ← 共用 fixtures
    ├── test_date_utils.py
    ├── test_number_utils.py
    ├── test_account_parser.py
    ├── test_account_mapper.py
    ├── test_voucher_grouper.py
    ├── test_validator.py
    ├── test_ledger_builder.py
    ├── test_balance_calc.py
    ├── test_config_reader.py
    ├── test_journal_reader.py
    └── test_integration.py
```

---

## 🔧 設定檔說明

### 系統設定檔.xlsx

| 工作表 | 用途 | 必填 |
|--------|------|------|
| **科目主檔** | 定義所有科目代碼、名稱、類別、正常餘額方向、排序 | ✅ 必須 |
| **科目對照表** | 將日記帳中的非標準寫法對應到標準科目代碼 | 選填 |
| **期初餘額** | 各科目的期初餘額 | 選填 |

詳細欄位說明請參閱 [docs/使用者操作手冊.md](docs/使用者操作手冊.md)。

---

## 🧾 科目餘額計算規則

科目餘額表與 INDEX 的「期初餘額 / 期末餘額」均使用**依類別判定方向**的帶正負號顯示：

- **資產、費用**：期末餘額 = 期初餘額 + 借方發生額 - 貸方發生額
- **負債、權益、收入（收益）**：期末餘額 = 期初餘額 + 貸方發生額 - 借方發生額

### 正負號判讀

- 資產/費用科目：**借方餘額為正**、**貸方餘額為負**
- 負債/權益/收入科目：**貸方餘額為正**、**借方餘額為負**

### 例子

- `1111 現金`（資產）：
    期初 `1,798,457`，借方 `0`，貸方 `3,609,578`
    → 期末 `1,798,457 + 0 - 3,609,578 = -1,811,121`
- `1432 累計折舊-房屋`（資產的抵減科目）：
    期初 `-702,777`，借方 `0`，貸方 `122,222`
    → 期末 `-702,777 + 0 - 122,222 = -824,999`

---

## 🧪 測試

```bash
# 執行全部測試
python -m pytest tests\ -v

# 執行特定模組測試
python -m pytest tests\test_date_utils.py -v

# 執行整合測試
python -m pytest tests\test_integration.py -v
```

測試項目分布於 `tests/` 各模組，請以實際執行結果為準。

---

## 📄 文件清單

| 文件 | 路徑 | 對象 |
|------|------|------|
| 本說明文件 | [README.md](README.md) | 開發者 |
| 使用者操作手冊 | [docs/使用者操作手冊.md](docs/使用者操作手冊.md) | 帳務人員 |
| 維護手冊 | [docs/維護手冊.md](docs/維護手冊.md) | 開發 / IT 維護人員 |
| 設計規格書 | [docs/最終規格書_v2.md](docs/最終規格書_v2.md) | 開發者 |

---

## 🧹 目錄清理建議

- `.venv`：**建議保留**（必要環境，可刪可重建）
- `.venv-1`、`.pytest_cache`、`__pycache__`：可安全刪除
- `~$*.xlsx`：Excel 鎖定暫存檔，請先關閉 Excel 再刪除

---

## 📝 授權

本專案為內部工具，僅供內部使用。
