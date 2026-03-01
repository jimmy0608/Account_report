"""
建立「操作面板.xlsm」— 含 VBA 巨集按鈕的 Excel 啟動器

使用 win32com (COM Automation) 建立 .xlsm 檔案，
內含「產生報表」按鈕，使用者點擊即可觸發 src.main 主程式。
"""

import os
import sys
import time
from pathlib import Path


def create_launcher():
    """建立操作面板.xlsm"""
    try:
        import win32com.client as win32
    except ImportError:
        print("❌ 需要 pywin32 套件：pip install pywin32")
        return

    base_dir = Path(__file__).parent.parent
    output_path = str(base_dir / "操作面板.xlsm")
    fallback_output_path = str(base_dir / "操作面板_更新版.xlsm")

    # === VBA 巨集程式碼 ===
    vba_code = r'''
' ============================================================
'  小企業簡易帳務報表工具 — VBA 啟動模組
' ============================================================

Sub 產生報表()
    '
    ' 觸發 Python 主程式，產生全部會計報表
    '
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("操作面板")

    ' --- 取得工作目錄 ---
    Dim basePath As String
    basePath = ThisWorkbook.Path

    If Len(basePath) = 0 Then
        MsgBox "請先儲存此檔案到專案資料夾後再執行。", vbExclamation, "尚未儲存"
        Exit Sub
    End If

    ' --- 找 Python 執行檔 ---
    Dim pythonExe As String
    pythonExe = basePath & "\.venv\Scripts\python.exe"

    If Dir(pythonExe) = "" Then
        ' 找不到 venv，嘗試 bat
        Dim batPath As String
        batPath = basePath & "\執行報表.bat"
        If Dir(batPath) <> "" Then
            pythonExe = ""
        Else
            MsgBox "找不到 Python 執行環境！" & vbCrLf & _
                   "請確認 .venv 資料夾或 執行報表.bat 存在。", _
                   vbCritical, "錯誤"
            Exit Sub
        End If
    End If

    ' --- 更新狀態 ---
    ws.Range("C12").Value = "⏳ 執行中，請稍候..."
    ws.Range("C13").Value = ""
    ws.Range("C14").Value = ""
    ws.Range("C12").Font.Color = RGB(0, 0, 0)
    Application.ScreenUpdating = True
    DoEvents

    ' --- 輸入報表年月 ---
    Dim ymInput As String
    Dim defaultYm As String
    defaultYm = CStr(Year(Date) - 1911) & Format(Month(Date), "00")
    ymInput = Trim(InputBox("請輸入報表年月（例：11501）" & vbCrLf & _
                            "可輸入民國(11501)或西元(202601)", _
                            "輸入報表年月", defaultYm))

    If ymInput = "" Then
        ws.Range("C12").Value = "⚠️ 已取消執行（未輸入年月）"
        ws.Range("C12").Font.Color = RGB(180, 120, 0)
        Exit Sub
    End If

    ' --- 執行 Python ---
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    wsh.CurrentDirectory = basePath

    Dim runCmd As String
    Dim exitCode As Long
    Dim q As String
    q = Chr(34)

    If pythonExe <> "" Then
        runCmd = q & pythonExe & q & " -m src.main " & q & ymInput & q
    Else
        runCmd = q & basePath & "\執行報表.bat" & q & " " & q & ymInput & q & " --no-pause"
    End If

    exitCode = wsh.Run(runCmd, 0, True)

    ' --- 顯示結果 ---
    Dim nowStr As String
    nowStr = Format(Now, "yyyy/mm/dd hh:nn:ss")

    If exitCode = 0 Then
        ws.Range("C12").Value = "✅ 報表產生完成！"
        ws.Range("C12").Font.Color = RGB(0, 128, 0)
        ws.Range("C13").Value = "產出時間：" & nowStr
        ws.Range("C14").Value = "輸出檔：<公司名稱>" & ymInput & "會計報表.xlsx"

        Dim ans As VbMsgBoxResult
        ans = MsgBox("報表已產生完成！" & vbCrLf & vbCrLf & _
                     "是否立即開啟輸出檔案？", _
                     vbYesNo + vbInformation, "完成")

        If ans = vbYes Then
            Dim outputFile As String
            outputFile = Dir(basePath & "\\*" & ymInput & "會計報表*.xlsx")
            If outputFile <> "" Then
                Workbooks.Open basePath & "\" & outputFile
            Else
                MsgBox "找不到輸出檔案（年月：" & ymInput & "）", vbExclamation
            End If
        End If
    Else
        Dim errPreview As String
        errPreview = "請手動執行 執行報表.bat 檢查詳細錯誤"

        ws.Range("C12").Value = "❌ 執行失敗（錯誤碼：" & exitCode & "）"
        ws.Range("C12").Font.Color = RGB(200, 0, 0)
        ws.Range("C13").Value = "執行時間：" & nowStr
        ws.Range("C14").Value = "詳細：" & errPreview
        MsgBox "報表產生失敗！" & vbCrLf & _
               "請確認以下檔案存在且格式正確：" & vbCrLf & _
               "  • 帳務資料.xlsx（日記帳）" & vbCrLf & _
               "  • 系統設定檔.xlsx（設定檔）" & vbCrLf & _
               "  • 若輸出檔開啟中，請先關閉後重試" & vbCrLf & _
               "" & vbCrLf & _
               "錯誤摘要：" & errPreview & vbCrLf & _
               "執行指令：" & runCmd, _
               vbCritical, "執行失敗"
    End If

    Set wsh = Nothing
End Sub

Private Function GetLastNonEmptyLine(filePath As String) As String
    On Error GoTo EH

    If Dir(filePath) = "" Then
        GetLastNonEmptyLine = ""
        Exit Function
    End If

    Dim fso As Object
    Dim ts As Object
    Dim content As String
    Dim lines() As String
    Dim i As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(filePath, 1, False)
    content = ts.ReadAll
    ts.Close

    If Len(content) = 0 Then
        GetLastNonEmptyLine = ""
        Exit Function
    End If

    lines = Split(Replace(content, vbCrLf, vbLf), vbLf)
    For i = UBound(lines) To LBound(lines) Step -1
        If Trim(lines(i)) <> "" Then
            GetLastNonEmptyLine = Trim(lines(i))
            Exit Function
        End If
    Next i

    GetLastNonEmptyLine = ""
    Exit Function

EH:
    GetLastNonEmptyLine = ""
End Function

Sub 開啟設定檔()
    '
    ' 開啟 系統設定檔.xlsx 進行科目設定
    '
    Dim configFile As String
    configFile = ThisWorkbook.Path & "\系統設定檔.xlsx"
    If Dir(configFile) <> "" Then
        Workbooks.Open configFile
    Else
        MsgBox "找不到設定檔：系統設定檔.xlsx", vbExclamation
    End If
End Sub

Sub 開啟輸出檔()
    '
    ' 開啟最近一次的輸出報表
    '
    Dim outputFile As String
    outputFile = Dir(ThisWorkbook.Path & "\\*會計報表*.xlsx")
    If outputFile <> "" Then
        Workbooks.Open ThisWorkbook.Path & "\" & outputFile
    Else
        MsgBox "找不到輸出檔案：*會計報表*.xlsx" & vbCrLf & _
               "請先執行「產生報表」", vbExclamation
    End If
End Sub

Sub 開啟日記帳()
    '
    ' 開啟日記帳原始檔案
    '
    Dim journalFile As String
    journalFile = ThisWorkbook.Path & "\帳務資料.xlsx"
    If Dir(journalFile) <> "" Then
        Workbooks.Open journalFile
    Else
        MsgBox "找不到日記帳：帳務資料.xlsx", vbExclamation
    End If
End Sub
'''

    print("⏳ 正在建立操作面板.xlsm ...")

    # --- 暫時啟用 VBA 專案存取 (Registry) ---
    import winreg
    reg_path = None
    original_value = None
    for ver in ["16.0", "15.0", "14.0"]:
        try:
            reg_path = rf"Software\Microsoft\Office\{ver}\Excel\Security"
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path, 0,
                                winreg.KEY_READ | winreg.KEY_WRITE)
            try:
                original_value, _ = winreg.QueryValueEx(key, "AccessVBOM")
            except FileNotFoundError:
                original_value = 0
            winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
            winreg.CloseKey(key)
            print(f"   ✓ 已暫時啟用 VBA 專案存取 (Office {ver})")
            break
        except Exception:
            reg_path = None
            continue

    if reg_path is None:
        print("⚠️  無法自動啟用 VBA 存取，請手動設定：")
        print("   Excel → 檔案 → 選項 → 信任中心 → 信任中心設定")
        print("   → 巨集設定 → 勾選「信任存取 VBA 專案物件模型」")
        return

    # --- COM Automation ---
    excel = None
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Add()

        # 刪除多餘工作表，只保留一個
        while wb.Sheets.Count > 1:
            wb.Sheets(wb.Sheets.Count).Delete()

        ws = wb.Sheets(1)
        ws.Name = "操作面板"

        # === 版面設計 ===
        # 欄寬
        ws.Columns("A").ColumnWidth = 3
        ws.Columns("B").ColumnWidth = 5
        ws.Columns("C").ColumnWidth = 50
        ws.Columns("D").ColumnWidth = 5

        # 標題
        title_cell = ws.Range("C2")
        title_cell.Value = "小企業簡易帳務報表工具"
        title_cell.Font.Size = 20
        title_cell.Font.Bold = True
        title_cell.Font.Color = RGB(33, 37, 41)

        subtitle_cell = ws.Range("C3")
        subtitle_cell.Value = "景麗企業股份有限公司"
        subtitle_cell.Font.Size = 14
        subtitle_cell.Font.Color = RGB(108, 117, 125)

        version_cell = ws.Range("C4")
        version_cell.Value = "v1.0 — 114年度"
        version_cell.Font.Size = 10
        version_cell.Font.Color = RGB(173, 181, 189)

        # 分隔線
        for col_letter in ["B", "C", "D"]:
            border_cell = ws.Range(f"{col_letter}5")
            border_cell.Borders(9).LineStyle = 1  # xlEdgeBottom = 9, xlContinuous = 1
            border_cell.Borders(9).Color = RGB(222, 226, 230)

        # 操作說明
        ws.Range("C7").Value = "📋 操作步驟："
        ws.Range("C7").Font.Bold = True
        ws.Range("C7").Font.Size = 12

        ws.Range("C8").Value = "① 確認 帳務資料.xlsx（日記帳）已放在同一資料夾"
        ws.Range("C9").Value = "② 確認 系統設定檔.xlsx（科目設定）已設定完成"
        ws.Range("C10").Value = "③ 點擊下方【產生報表】按鈕"

        for r in range(8, 11):
            ws.Range(f"C{r}").Font.Size = 11
            ws.Range(f"C{r}").Font.Color = RGB(73, 80, 87)

        # 狀態區標題
        ws.Range("C12").Value = "尚未執行"
        ws.Range("C12").Font.Color = RGB(173, 181, 189)
        ws.Range("C12").Font.Size = 11

        # === 按鈕 ===
        # Form Control Button constant
        xlButtonControl = 0

        # 產生報表按鈕 (主按鈕)
        btn1 = ws.Shapes.AddFormControl(
            xlButtonControl,
            ws.Range("C15").Left,
            ws.Range("C15").Top,
            220, 45
        )
        btn1.TextFrame.Characters().Text = "📊  產生報表"
        btn1.OnAction = "Module_Report.產生報表"
        btn1.TextFrame.Characters().Font.Size = 16
        btn1.TextFrame.Characters().Font.Bold = True

        # 輔助按鈕列
        btn_width = 145
        btn_height = 30
        left_start = ws.Range("C19").Left

        # 開啟設定檔
        btn2 = ws.Shapes.AddFormControl(
            xlButtonControl,
            left_start, ws.Range("C19").Top,
            btn_width, btn_height
        )
        btn2.TextFrame.Characters().Text = "⚙️  開啟設定檔"
        btn2.OnAction = "Module_Report.開啟設定檔"
        btn2.TextFrame.Characters().Font.Size = 11

        # 開啟輸出檔
        btn3 = ws.Shapes.AddFormControl(
            xlButtonControl,
            left_start + btn_width + 10,
            ws.Range("C19").Top,
            btn_width, btn_height
        )
        btn3.TextFrame.Characters().Text = "📄  開啟輸出報表"
        btn3.OnAction = "Module_Report.開啟輸出檔"
        btn3.TextFrame.Characters().Font.Size = 11

        # 開啟日記帳
        btn4 = ws.Shapes.AddFormControl(
            xlButtonControl,
            left_start, ws.Range("C21").Top,
            btn_width, btn_height
        )
        btn4.TextFrame.Characters().Text = "📒  開啟日記帳"
        btn4.OnAction = "Module_Report.開啟日記帳"
        btn4.TextFrame.Characters().Font.Size = 11

        # 底部說明
        ws.Range("C24").Value = "─────────────────────────────────────"
        ws.Range("C24").Font.Color = RGB(222, 226, 230)

        ws.Range("C25").Value = "📁 檔案說明："
        ws.Range("C25").Font.Bold = True
        ws.Range("C25").Font.Size = 10
        ws.Range("C26").Value = "• 帳務資料.xlsx — 日記帳原始資料（輸入）"
        ws.Range("C27").Value = "• 系統設定檔.xlsx — 科目主檔 / 對照表 / 期初餘額（設定）"
        ws.Range("C28").Value = "• 公司報表產出檔.xlsx — 完整會計報表（輸出）"
        for r in range(26, 29):
            ws.Range(f"C{r}").Font.Size = 9
            ws.Range(f"C{r}").Font.Color = RGB(108, 117, 125)

        # 整體背景色
        ws.Range("A1:D30").Interior.Color = RGB(255, 255, 255)

        # 隱藏格線
        excel.ActiveWindow.DisplayGridlines = False

        # === 注入 VBA 巨集 ===
        vb_module = wb.VBProject.VBComponents.Add(1)  # 1 = vbext_ct_StdModule
        vb_module.Name = "Module_Report"
        vb_module.CodeModule.AddFromString(vba_code)

        # === 儲存為 .xlsm ===
        # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
        try:
            wb.SaveAs(output_path, FileFormat=52)
        except Exception:
            print(f"⚠️  無法覆寫 {Path(output_path).name}（可能正在開啟中），改存為 {Path(fallback_output_path).name}")
            output_path = fallback_output_path
            wb.SaveAs(output_path, FileFormat=52)
        wb.Close(False)

        print(f"✅ 已建立：{output_path}")
        print()
        print("📌 使用方式：")
        print("   1. 用 Excel 開啟「操作面板.xlsm」")
        print("   2. 如果出現安全性警告，點擊「啟用巨集」")
        print("   3. 點擊【產生報表】按鈕即可")

    except Exception as e:
        print(f"❌ 建立失敗：{e}")
        print()
        if "Programmatic access to Visual Basic Project" in str(e):
            print("⚠️  需要開啟 Excel 巨集存取權限：")
            print("   Excel → 檔案 → 選項 → 信任中心 → 信任中心設定")
            print("   → 巨集設定 → 勾選「信任存取 VBA 專案物件模型」")
            print()
            print("   開啟後請重新執行此腳本。")
        raise
    finally:
        if excel:
            excel.Quit()
        # --- 恢復 Registry ---
        if reg_path is not None:
            try:
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path, 0,
                                    winreg.KEY_WRITE)
                winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD,
                                  original_value if original_value else 0)
                winreg.CloseKey(key)
                print("   ✓ 已恢復 VBA 專案存取設定")
            except Exception:
                pass


def RGB(r, g, b):
    """Excel COM 的 RGB 色碼（BGR 格式）"""
    return r + (g * 256) + (b * 256 * 256)


if __name__ == "__main__":
    create_launcher()
