# 🔧 VBA 維護手冊

> **適用檔案**：`會計帳系統.xlsm`  
> **適用對象**：維護人員 / 開發人員  
> **版本**：v1.1  
> **最後更新**：2026/04/29

---

## 目錄

1. [專案架構](#1-專案架構)
2. [模組責任與重要細節](#2-模組責任與重要細節)
3. [主要資料流](#3-主要資料流)
4. [重要全域變數](#4-重要全域變數)
5. [關鍵函式說明](#5-關鍵函式說明)
6. [VBA 維護守則（必讀）](#6-vba-維護守則必讀)
7. [常見 Bug 與已知修正](#7-常見-bug-與已知修正)
8. [除錯流程](#8-除錯流程)
9. [新增科目類型](#9-新增科目類型)
10. [新增報表工作表](#10-新增報表工作表)
11. [備份與版本管理](#11-備份與版本管理)
12. [發版前檢查清單](#12-發版前檢查清單)

---

## 1. 專案架構

```
會計帳系統.xlsm
├── modTypes       型別定義 + 基礎工具函式（ParseROCDate、ParseAmt、SafeStr）
├── modProcess     資料讀取 + 分錄建立 + 傳票驗證 + 分類帳建立 + 餘額計算
├── modReport      全部報表工作表的輸出邏輯
└── modMain        使用者入口 + 畫面控制 + 統一例外處理

ref/vba/           ← VBA 模組備份（.bas 純文字）
├── modTypes.bas
├── modProcess.bas
├── modReport.bas
└── modMain.bas
```

> 每次重大修改後請重新匯出 `.bas` 備份，確保文字版本與活頁簿同步。

---

## 2. 模組責任與重要細節

### modTypes（型別 + 工具）

| 職責 | 細節 |
|------|------|
| 資料型別（Type）| `TAccountMaster`、`TOpeningBalance`、`TJournalEntry`、`TVoucher`、`TValidationError`、`TLedgerEntry`、`TAccountLedger`、`TAccountBalance` |
| 日期解析 | `ParseROCDate(v)`：支援民國（`114/03/31`）與西元格式，失敗回傳 `Null` |
| 金額解析 | `ParseAmt(v)`：移除千分位與貨幣符號後轉 `Double`，失敗回傳 `Null` |
| 字串工具 | `SafeStr(v)`：安全地將任意 Variant 轉字串，`Null`/`Empty` 均回傳 `""` |
| 日期格式化 | `FmtROC(d)`：將 Date 轉民國年字串，例如 `114/03/31` |

> `ParseROCDate` 與 `ParseAmt` 主動回傳 `Null` 表示解析失敗，呼叫端必須先 `IsNull()` 再轉型。

### modProcess（資料管線）

| 職責 | 細節 |
|------|------|
| 載入主檔 | 從 `系統設定檔.xlsx` 讀入科目主檔、對照表 |
| 載入期初餘額 | 從 `系統設定檔.xlsx` 讀入期初餘額並寫入 `gOpenBals` |
| 解析日記帳 | 逐列讀取 `帳務資料.xlsx` → 日期繼承、科目解析 → 呼叫 `CreateEntry` |
| 建立分錄 | `CreateEntry`：科目解析 + 對照轉換，失敗寫 `CRITICAL` 錯誤 |
| 傳票驗證 | `ValidateVouchers`：檢核每張傳票借貸是否平衡 |
| 分類帳 | 按科目代碼聚合分錄，計算逐筆餘額 |
| 餘額彙總 | 計算各科目期末餘額、方向（借 / 貸）|
| 錯誤累積 | `AddError`：統一寫入 `gErrors`，含 CRITICAL / WARNING 分級 |

### modReport（報表輸出）

| 職責 | 細節 |
|------|------|
| 總控 | `GenerateReport(ymInput)`：依是否有 CRITICAL 決定輸出模式 |
| 完整報表 | INDEX + 日記帳整理 + 合併分類帳 + 科目餘額表 + 資產負債表 + 損益表 + 錯誤清單 |
| 僅錯誤報表 | 有 CRITICAL 時：只輸出錯誤清單 + 日記帳整理 |
| 樣式 | 統一定義字型、顏色、邊框常數，避免各工作表重複拼湊 |

### modMain（使用者入口）

| 職責 | 細節 |
|------|------|
| 入口 | `產生報表()`：清除面板狀態 → 輸入年月 → 呼叫 `ProcessAllData` → 呼叫 `GenerateReport` → 更新面板 |
| 例外出口 | `ErrHandler`：恢復 Excel 設定 → 寫面板 → 彈出 MsgBox |
| 輔助按鈕 | `開啟輸出報表()`、`開啟設定()`：尋找並開啟對應 Excel 檔案 |

---

## 3. 主要資料流

```
系統設定檔.xlsx                      帳務資料.xlsx
  └─ 科目主檔 / 對照表 / 期初餘額          └─ 日記帳
          │                                     │
          └─────────────┬───────────────────────┘
                        ▼
               ProcessAllData()              ← modProcess
                  │
                  ├─ LoadAccountMaster()     載入科目主檔 → gAccounts[]
                  ├─ LoadMappings()          載入對照表   → gMappings[]
                  ├─ LoadOpeningBalances()   載入期初餘額 → gOpenBals[]
                  ├─ ParseJournal()          解析日記帳
                  │     └─ CreateEntry()     建立分錄     → gEntries[]
                  ├─ GroupVouchers()         分組傳票     → gVouchers[]
                  ├─ ValidateVouchers()      借貸平衡驗證 → gErrors[]
                  ├─ BuildLedger()           建立分類帳   → gLedgers[]
                  └─ CalcBalances()          計算餘額     → gBalances[]
                        │
                        ▼
               GenerateReport(ymInput)       ← modReport
                  │
                  ├─ (有 CRITICAL？)
                  │     ✔ → 寫錯誤清單 + 日記帳整理
                  │     ✘ → 寫 7 個工作表
                  └─ 儲存輸出 Excel
```

---

## 4. 重要全域變數

> 定義在 `modProcess`，供 `modReport` 讀取。

| 變數名稱       | 型別                  | 說明                          |
|--------------|----------------------|------------------------------|
| `gAccounts`  | `TAccountMaster()`   | 科目主檔陣列                   |
| `gAccCnt`    | `Long`               | 科目主檔筆數                   |
| `gMappings`  | `TAccountMapping()`  | 對照表陣列                     |
| `gMapCnt`    | `Long`               | 對照表筆數                     |
| `gOpenBals`  | `TOpeningBalance()`  | 期初餘額陣列                   |
| `gOBCnt`     | `Long`               | 期初餘額筆數                   |
| `gEntries`   | `TJournalEntry()`    | 標準化分錄陣列                 |
| `gEntryCnt`  | `Long`               | 分錄筆數                       |
| `gVouchers`  | `TVoucher()`         | 傳票陣列                       |
| `gVouCnt`    | `Long`               | 傳票張數                       |
| `gErrors`    | `TValidationError()` | 錯誤陣列                       |
| `gErrCnt`    | `Long`               | 錯誤筆數                       |
| `gHasCritical`| `Boolean`           | 是否有 CRITICAL 錯誤           |
| `gLedgers`   | `TAccountLedger()`   | 科目分類帳陣列                 |
| `gLE`        | `TLedgerEntry()`     | 分類帳明細陣列（共用Pool）      |
| `gBalances`  | `TAccountBalance()`  | 科目餘額陣列                   |

---

## 5. 關鍵函式說明

### ParseROCDate(v) → Variant（Date 或 Null）

```vba
' 呼叫方式（正確）：
Dim pd As Variant
pd = ParseROCDate(ws.Cells(r, 1).Value)
If Not IsNull(pd) Then
    curDate = CDate(pd)   ' 確認非 Null 後才轉型
End If

' ❌ 錯誤方式（會觸發 Null 的使用不正確）：
curDate = CDate(ParseROCDate(ws.Cells(r, 1).Value))  ' 若傳回 Null 直接炸
```

### ParseAmt(v) → Variant（Double 或 Null）

```vba
' 呼叫方式（正確）：
Dim amt As Variant
amt = ParseAmt(ws.Cells(r, colJ).Value)
If IsNull(amt) Then
    v = 0
Else
    v = CDbl(amt)   ' 確認非 Null 後才轉型
End If

' ❌ 錯誤方式（IIf 兩邊都會被求值）：
v = IIf(IsNull(amt), 0, CDbl(amt))  ' amt=Null 時 CDbl(amt) 仍被執行！
```

### AddError(rn, dv, av, sv, et, em, severity)

```vba
' 參數
'   rn       = 來源列號（字串）
'   dv       = 日期值（字串）
'   av       = 科目文字
'   sv       = 摘要文字
'   et       = 錯誤類型（例如「科目不存在」）
'   em       = 錯誤訊息（詳細說明）
'   severity = "CRITICAL" 或 "WARNING"
```

### NzErrDesc() → String

```vba
' 安全取得 Err.Description，避免其為 Null 時串接運算二次炸裂
Private Function NzErrDesc() As String
    On Error Resume Next
    Dim v As Variant: v = Err.Description
    If IsNull(v) Then
        NzErrDesc = "(無錯誤描述)"
    Else
        NzErrDesc = Trim$(CStr(v))
        If Len(NzErrDesc) = 0 Then NzErrDesc = "(無錯誤描述)"
    End If
End Function
```

---

## 6. VBA 維護守則（必讀）

### 6.1 Null 防護原則

| 狀況 | 正確做法 | 錯誤做法 |
|------|---------|----------|
| 解析日期後轉型 | `If Not IsNull(pd) Then curDate = CDate(pd)` | `curDate = CDate(ParseROCDate(...))` |
| 解析金額後轉型 | `If IsNull(amt) Then v=0 Else v=CDbl(amt)` | `IIf(IsNull(amt), 0, CDbl(amt))` |
| 顯示錯誤文字 | `NzErrDesc()` | `Err.Description`（可能為 Null） |
| 讀取儲存格文字 | `SafeStr(cell.Value)` | `CStr(cell.Value)` |

> **VBA `IIf` 特性**：不同於大多數語言的三元運算子，VBA 的 `IIf` 會**同時求值兩個分支**。  
> 若 `false_part` 含有對 Null 的轉型，即使條件為 True、false_part 不會被用到，仍會觸發錯誤。

### 6.2 錯誤處理原則

1. 所有公開 Sub 的例外請統一走 `ErrHandler`，使用 `On Error GoTo ErrHandler`。
2. `ErrHandler` 區塊必須先恢復：
   - `Application.Calculation = xlCalculationAutomatic`
   - `Application.ScreenUpdating = True`
3. 顯示錯誤訊息一律使用 `NzErrDesc()`，不直接串接 `Err.Description`。
4. 私有（Private）輔助函式可使用 `On Error Resume Next` + 自行回傳 Null / 預設值。

### 6.3 陣列管理

- 全域陣列（`gEntries`、`gErrors` 等）採動態擴容：使用 `ReDim Preserve`，並預留容量避免過於頻繁重新配置。
- 修改陣列結構（新增欄位到 `TJournalEntry` 等 Type）後，**所有讀寫該 Type 的地方都必須同步更新**。

### 6.4 Excel 應用程式狀態

- 執行前關閉：`Application.Calculation = xlCalculationManual`、`Application.ScreenUpdating = False`。
- **不論成功或失敗皆需恢復**，否則 Excel 會凍結在手動計算模式。
- `modMain` 的 `ErrHandler` 已含恢復邏輯，請勿在其他地方單獨關閉後忘記恢復。

---

## 7. 常見 Bug 與已知修正

### Bug 1：「Null 的使用不正確」（Runtime Error 94）

| 項目 | 內容 |
|------|------|
| 症狀 | 按下「產生報表」出現錯誤視窗，或面板顯示「執行失敗：Null 的使用不正確」 |
| 根本原因 | `IIf(IsNull(amt), 0, CDbl(amt))` — `IIf` 兩邊同時求值，`amt=Null` 時 `CDbl` 炸裂 |
| 修正版本 | v1.1（2026/04/29） |
| 修正位置 | `modProcess`，LoadOpeningBalances 子程序 |
| 修正方式 | 改為 `If IsNull(amt) Then .Amount = 0 Else .Amount = CDbl(amt) End If` |

### Bug 2：錯誤處理器本身觸發「Null 的使用不正確」

| 項目 | 內容 |
|------|------|
| 症狀 | 原始錯誤被蓋掉，出現 `ErrHandler` 本身的 Null 錯誤 |
| 根本原因 | `ws.Range("C12").Value = "...: " & Err.Description`，`Err.Description` 有時為 Null |
| 修正版本 | v1.1（2026/04/29） |
| 修正位置 | `modMain`，`ErrHandler` 區塊 |
| 修正方式 | 新增 `NzErrDesc()` 包裝函式，所有顯示改用 `NzErrDesc()` |

---

## 8. 除錯流程

### 8.1 開啟 VBA 編輯器

1. 在 Excel 中按 `Alt + F11` 開啟 VBE
2. 左側「專案總管」展開 `會計帳系統.xlsm` → 找對應模組

### 8.2 先編譯確認無語法錯誤

1. 在 VBE 功能列：`Debug → Compile VBAProject`
2. 若有語法錯誤會直接停在問題行

### 8.3 加中斷點逐步追蹤

建議在下列位置加中斷點（F9 切換）：

| 建議位置 | 追蹤目的 |
|---------|----------|
| `ProcessAllData` 開頭 | 確認主檔、期初餘額載入筆數 |
| `CreateEntry` 開頭 | 確認每列的科目解析結果 |
| `ValidateVouchers` 開頭 | 確認傳票分組是否正確 |
| `GenerateReport` 開頭 | 確認 `gHasCritical` 狀態 |
| `AddError` 呼叫行 | 確認哪一筆觸發錯誤 |

### 8.4 重要監看變數

在「監看式（Watch）」視窗加入：

```
gEntryCnt        → 確認分錄數量
gErrCnt          → 確認錯誤累積
gHasCritical     → 確認是否有重大錯誤
gVouCnt          → 確認傳票張數
```

### 8.5 逐步執行快捷鍵

| 快捷鍵 | 動作 |
|--------|------|
| `F5`   | 執行到下一個中斷點 |
| `F8`   | 逐行執行（Step Into）|
| `Shift+F8` | 執行完當前 Sub（Step Over）|
| `Ctrl+Shift+F8` | 跳出當前 Sub（Step Out）|
| `Ctrl+Break` | 中斷執行 |

---

## 9. 新增科目類型

若需要在系統中新增一個科目大類（例如新增「其他收支」類別）：

1. **`modTypes`**：確認 `TAccountMaster.Category` 型別夠長（目前為 `String`，無長度限制）
2. **`modProcess`**：`InferCategoryFromCode()` — 依科目代碼首碼自動推斷類別，需加入新類別的對應邏輯
3. **`modReport`** — 資產負債表與損益表的分類輸出邏輯，需加入新類別的分組與顯示處理
4. 測試：使用含新類別科目的測試資料，確認報表分組正確

---

## 10. 新增報表工作表

以新增「現金流量表」為例：

### 步驟一：在 modReport 新增輸出 Sub

```vba
Private Sub WritecashflowSheet(wb As Workbook)
    Dim ws As Worksheet
    ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = "現金流量表"
    ' ... 寫入邏輯 ...
End Sub
```

### 步驟二：在 GenerateReport 呼叫

```vba
' 在 GenerateReport 內，完整報表模式下加入：
WriteCashFlowSheet wb
```

### 步驟三：在 INDEX 工作表加入連結

在 `WriteIndexSheet` 子程序內加入對應的超連結列。

### 步驟四：測試驗證

1. 正常資料 → 確認工作表存在、格式正確
2. 無資料 → 確認空表格標頭正常顯示
3. 含 CRITICAL 錯誤 → 確認此工作表**不**出現在僅錯誤模式輸出中

---

## 11. 備份與版本管理

### 活頁簿備份

每次重大修改前請另存新檔：

```
會計帳系統_backup_YYYYMMDD_HHMM.xlsm
```

建議存放於 `ref/backup/` 資料夾。

### VBA 模組匯出（.bas）

修改後請執行以下 Python 腳本重新匯出（此腳本已存在於 `ref/vba/` 目錄旁）：

```powershell
cd d:\JIMMY\會計帳作業
.venv\Scripts\python.exe -c "
import win32com.client as win32
from pathlib import Path
excel = win32.DispatchEx('Excel.Application')
excel.Visible = False
wb = excel.Workbooks.Open(str(Path('會計帳系統.xlsm').resolve()))
vb = wb.VBProject.VBComponents
out = Path('ref/vba'); out.mkdir(exist_ok=True)
for i in range(1, vb.Count+1):
    c=vb(i); n=c.CodeModule.CountOfLines
    if n>0: (out/f'{c.Name}.bas').write_text(c.CodeModule.Lines(1,n),encoding='utf-8-sig')
wb.Close(False); excel.Quit(); print('done')
"
```

### 修改日誌建議格式

在本手冊底部或獨立 `CHANGELOG.md` 中維護：

```
## v1.1 — 2026/04/29
- 修正：modProcess Bug1（IIf + Null 金額炸裂）
- 修正：modMain Bug2（ErrHandler 二次 Null 錯誤）
- 新增：NzErrDesc() 安全函式
- 新增：VBA 各模組中文維護註解
```

---

## 12. 發版前檢查清單

### 功能驗證

- [ ] 使用**正常資料**執行，確認 7 個工作表均輸出
- [ ] 使用**含科目錯誤的資料**執行，確認 CRITICAL 僅輸出錯誤清單+日記帳
- [ ] 使用**借貸不平衡的資料**執行，確認 WARNING 正確出現在錯誤清單
- [ ] 使用**期初餘額有空白**的資料執行，確認不出現 Null 錯誤
- [ ] 輸出檔若已開啟，確認提示後流水號正常

### 程式碼檢查

- [ ] `Debug → Compile VBAProject` 無語法錯誤
- [ ] 所有 `CDate()` 前均有 `IsNull()` 保護
- [ ] 所有 `CDbl()` 前均有 `IsNull()` 保護（無裸露的 `IIf(IsNull,0,CDbl(...))`）
- [ ] `ErrHandler` 中無直接串接 `Err.Description`
- [ ] 使用 `Application.Calculation = xlCalculationAutomatic` 的地方有對應恢復邏輯

### 備份

- [ ] 匯出 `.bas` 到 `ref/vba/`
- [ ] 活頁簿另存備份（`ref/backup/` 或同目錄含日期命名）
- [ ] 更新本手冊版本號與日期
