Option Explicit

' [維護註解] 主流程：清狀態 -> 讀輸入年月 -> 處理資料 -> 產生報表 -> 回寫畫面
' [維護註解] 若要改執行順序，請同步檢查 ProcessAllData 與 GenerateReport 的相依關係

Public Sub 產生報表()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("操作面板")
    
    ' 清除狀態
    ws.Range("C12").Value = "? 執行中，請稍候..."
    ws.Range("C13").Value = "": ws.Range("C14").Value = ""
    ws.Range("C12").Font.Color = RGB(0, 0, 0)
    Application.ScreenUpdating = True
    DoEvents
    
    ' 輸入報表年月
    Dim defaultYm As String
    defaultYm = CStr(Year(Date) - 1911) & Format(Month(Date), "00")
    Dim ymInput As String
    ymInput = Trim(InputBox("請輸入報表年月（例：11501）" & vbCrLf & _
                            "可輸入民國(11501)或西元(202601)", _
                            "輸入報表年月", defaultYm))
    If ymInput = "" Then
        ws.Range("C12").Value = "?? 已取消執行"
        ws.Range("C12").Font.Color = RGB(180, 120, 0)
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    On Error GoTo ErrHandler
    
    ' 1. 處理所有資料
    ProcessAllData
    
    ' 2. 產生報表
    Dim outFile As String
    outFile = GenerateReport(ymInput)
    
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    
    ' 3. 更新狀態
    Dim nowStr As String: nowStr = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Dim critCnt As Long, warnCnt As Long
    Dim i As Long
    For i = 1 To gErrCnt
        If gErrors(i).Severity = "CRITICAL" Then critCnt = critCnt + 1 Else warnCnt = warnCnt + 1
    Next i
    
    If gHasCritical Then
        ws.Range("C12").Value = "? " & nowStr & " 有重大錯誤，請查看錯誤清單"
        ws.Range("C12").Font.Color = RGB(200, 0, 0)
    Else
        ws.Range("C12").Value = "? " & nowStr & " 報表產生完成！"
        ws.Range("C12").Font.Color = RGB(0, 128, 0)
    End If
    ws.Range("C13").Value = "匯入 " & gEntryCnt & " 筆，重大錯誤 " & critCnt & " 筆，警告 " & warnCnt & " 筆"
    ws.Range("C14").Value = "輸出檔：" & outFile
    
    Dim ans As VbMsgBoxResult
    If gHasCritical Then
        ans = MsgBox("有 " & critCnt & " 筆重大錯誤。" & vbCrLf & _
                     "僅產出錯誤清單和日記帳整理。" & vbCrLf & vbCrLf & _
                     "是否開啟報表檢視錯誤？", vbYesNo + vbExclamation, "有錯誤")
    Else
        ans = MsgBox("報表已產生完成！" & vbCrLf & _
                     "匯入 " & gEntryCnt & " 筆分錄" & vbCrLf & vbCrLf & _
                     "是否立即開啟輸出檔案？", vbYesNo + vbInformation, "完成")
    End If
    If ans = vbYes And outFile <> "" Then Workbooks.Open outFile
    Exit Sub

' [維護註解] 統一錯誤出口：先恢復 Excel 計算/畫面，再顯示錯誤，避免 UI 卡住
' [維護註解] 透過 NzErrDesc() 避免 Err.Description 為 Null 造成二次錯誤

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ws.Range("C12").Value = "執行失敗：" & NzErrDesc()
    ws.Range("C12").Font.Color = RGB(200, 0, 0)
    ws.Range("C13").Value = "錯誤代碼：" & Err.Number & " 位置：" & Erl
    MsgBox "執行失敗！" & vbCrLf & vbCrLf & _
           "錯誤：" & NzErrDesc() & vbCrLf & _
           "代碼：" & Err.Number, vbCritical, "錯誤"
End Sub

Public Sub 開啟輸出報表()
    Dim f As String
    f = dir(ThisWorkbook.Path & "\*會計報表*.xlsx")
    If f = "" Then
        MsgBox "找不到輸出檔案，請先執行「產生報表」。", vbExclamation
    Else
        Workbooks.Open ThisWorkbook.Path & "\" & f
    End If
End Sub

Public Sub 開啟設定()
    ThisWorkbook.Sheets("科目主檔").Activate
End Sub


Private Function NzErrDesc() As String
    On Error Resume Next
    Dim v As Variant
    v = Err.Description
    If IsNull(v) Then
        NzErrDesc = "(無錯誤描述)"
    Else
        NzErrDesc = Trim$(CStr(v))
        If Len(NzErrDesc) = 0 Then NzErrDesc = "(無錯誤描述)"
    End If
End Function