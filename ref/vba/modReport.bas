Option Explicit

Private Const FONT_NAME As String = "微軟正黑體"
Private Const CLR_HEADER As Long = 4473796   ' #4472C4
Private Const CLR_DEBIT As Long = 1402117    ' #1565C0
Private Const CLR_CREDIT As Long = 2697800   ' #C62828
Private Const CLR_LINK As Long = 356289      ' #0563C1
Private Const CLR_GRAY As Long = 8421504     ' #808080
Private Const CLR_CAT_BG As Long = 16576227  ' #E3F2FD
Private Const CLR_SUB_BG As Long = 15921906  ' #F2F2F2
Private Const CLR_TOT_BG As Long = 14277081  ' #D9D9D9
Private Const CLR_ERR_BG As Long = 14737663  ' #FFE0E0
Private Const CLR_ALT_BG As Long = 16382457  ' #F9F9F9
Private Const CLR_ACCT_BG As Long = 15986387 ' #DAEEF3
Private Const CATS As String = "資產,負債,權益,收入,費用"

' ========================================
' 產生所有報表到新 Workbook
' ========================================
Public Function GenerateReport(ymInput As String) As String
    ' 回傳輸出檔名或空字串
    Dim outWb As Workbook
    Set outWb = Workbooks.Add
    ' 刪除預設工作表只保留一個
    Application.DisplayAlerts = False
    Do While outWb.Sheets.Count > 1: outWb.Sheets(outWb.Sheets.Count).Delete: Loop
    Application.DisplayAlerts = True
    outWb.Sheets(1).Name = "TMP"
    
    Dim normPeriod As String: normPeriod = NormalizePeriod(gPeriod)
    
    ' 1. 寫合併分類帳（取得位置 map）
    Dim ledgerRows() As Long
    WriteLedgerSheet outWb, normPeriod, ledgerRows
    
    ' 2. 寫 INDEX
    WriteIndexSheet outWb, normPeriod, ledgerRows
    
    ' 3. 寫日記帳整理
    WriteJournalSheet outWb, normPeriod
    
    ' 4. 寫科目餘額表
    WriteTrialBalSheet outWb, normPeriod
    
    If Not gHasCritical Then
        ' 5. 資產負債表
        WriteBalanceSheet outWb, normPeriod
        ' 6. 損益表
        WriteIncomeSheet outWb, normPeriod
    End If
    
    ' 7. 錯誤清單
    WriteErrorSheet outWb
    
    ' 刪除 TMP 並重排
    Application.DisplayAlerts = False
    If SheetExists(outWb, "TMP") Then outWb.Sheets("TMP").Delete
    Application.DisplayAlerts = True
    ReorderSheets outWb
    
    ' 存檔
    Dim outPath As String
    outPath = BuildOutputPath(ymInput)
    outWb.SaveAs outPath, xlOpenXMLWorkbook
    GenerateReport = outWb.FullName
    outWb.Close False
End Function

Private Function BuildOutputPath(ym As String) As String
    Dim base As String: base = ThisWorkbook.Path
    Dim fn As String: fn = gCompany & ym & "會計報表"
    Dim fp As String: fp = base & "\" & fn & ".xlsx"
    If dir(fp) = "" Then BuildOutputPath = fp: Exit Function
    Dim n As Long
    For n = 1 To 99
        fp = base & "\" & fn & "_" & Format(n, "00") & ".xlsx"
        If dir(fp) = "" Then BuildOutputPath = fp: Exit Function
    Next n
    BuildOutputPath = base & "\" & fn & "_99.xlsx"
End Function

Private Function NormalizePeriod(p As String) As String
    NormalizePeriod = p
    If Left(p, 3) = "期間：" Or Left(p, 3) = "期間:" Then
        NormalizePeriod = Trim(Mid(p, 4))
    End If
End Function

' === 共用格式 ===
Private Sub HdrStyle(ws As Worksheet, r As Long, maxC As Long)
    Dim c As Long
    For c = 1 To maxC
        With ws.Cells(r, c)
            .Font.Name = FONT_NAME: .Font.Size = 11: .Font.Bold = True: .Font.Color = vbWhite
            .Interior.Color = CLR_HEADER
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
        End With
    Next c
End Sub

Private Sub DataStyle(ws As Worksheet, r As Long, maxC As Long)
    Dim c As Long
    For c = 1 To maxC
        With ws.Cells(r, c)
            .Font.Name = FONT_NAME: .Font.Size = 10
            .Borders.LineStyle = xlContinuous
        End With
    Next c
End Sub

Private Sub SubStyle(ws As Worksheet, r As Long, maxC As Long)
    Dim c As Long
    For c = 1 To maxC
        With ws.Cells(r, c)
            .Font.Name = FONT_NAME: .Font.Size = 10: .Font.Bold = True
            .Interior.Color = CLR_SUB_BG: .Borders.LineStyle = xlContinuous
        End With
    Next c
End Sub

Private Sub TotStyle(ws As Worksheet, r As Long, maxC As Long)
    Dim c As Long
    For c = 1 To maxC
        With ws.Cells(r, c)
            .Font.Name = FONT_NAME: .Font.Size = 10: .Font.Bold = True
            .Interior.Color = CLR_TOT_BG: .Borders.LineStyle = xlContinuous
        End With
    Next c
End Sub

Private Sub TitleCell(ws As Worksheet, r As Long, c As Long, txt As String, sz As Long)
    With ws.Cells(r, c)
        .Value = txt: .Font.Name = FONT_NAME: .Font.Size = sz: .Font.Bold = True
    End With
End Sub

Private Sub AmtCell(ws As Worksheet, r As Long, c As Long, v As Double, isDebit As Boolean)
    With ws.Cells(r, c)
        If v <> 0 Then .Value = v
        .NumberFormat = "#,##0"
        .HorizontalAlignment = xlRight
        If isDebit Then .Font.Color = CLR_DEBIT Else .Font.Color = CLR_CREDIT
    End With
End Sub

Private Function SheetExists(wb As Workbook, sn As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next: Set ws = wb.Sheets(sn): On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

Private Sub ReorderSheets(wb As Workbook)
    Dim order As Variant
    order = Array("INDEX", "日記帳整理", "合併分類帳", "科目餘額表", "資產負債表", "損益表", "錯誤清單")
    Dim pos As Long: pos = 1
    Dim i As Long
    For i = 0 To UBound(order)
        If SheetExists(wb, CStr(order(i))) Then
            wb.Sheets(CStr(order(i))).Move Before:=wb.Sheets(pos)
            pos = pos + 1
        End If
    Next i
End Sub

' ========================================
' INDEX 工作表
' ========================================
Private Sub WriteIndexSheet(wb As Workbook, period As String, ledgerRows() As Long)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "INDEX"
    
    TitleCell ws, 1, 3, gCompany & " — 會計科目索引", 14
    TitleCell ws, 2, 3, period, 12
    
    ' 標題列
    Dim headers As Variant
    headers = Array("No.", "科目代碼", "科目名稱", "期初餘額", "借方筆數", "借方發生數", "貸方筆數", "貸方發生數", "期末餘額")
    Dim c As Long
    For c = 1 To 9: ws.Cells(3, c).Value = headers(c - 1): Next c
    HdrStyle ws, 3, 9
    
    Dim r As Long: r = 4
    Dim i As Long
    For i = 1 To gBalCnt
        ws.Cells(r, 1).Value = i: ws.Cells(r, 1).HorizontalAlignment = xlCenter
        ws.Cells(r, 2).Value = "'" & gBalances(i).Code: ws.Cells(r, 2).HorizontalAlignment = xlCenter
        ws.Cells(r, 3).Value = gBalances(i).Name
        ' 超連結到分類帳
        If i <= UBound(ledgerRows) And ledgerRows(i) > 0 Then
            ws.Hyperlinks.Add Anchor:=ws.Cells(r, 3), _
                Address:="", SubAddress:="'合併分類帳'!A" & ledgerRows(i), _
                TextToDisplay:=gBalances(i).Name
            ws.Cells(r, 3).Font.Color = CLR_LINK
        End If
        
        ws.Cells(r, 4).Value = gBalances(i).OpeningBalance: ws.Cells(r, 4).NumberFormat = "#,##0"
        ws.Cells(r, 5).Value = gBalances(i).DebitCount: ws.Cells(r, 5).HorizontalAlignment = xlCenter
        ws.Cells(r, 6).Value = gBalances(i).DebitTotal: ws.Cells(r, 6).NumberFormat = "#,##0"
        ws.Cells(r, 6).Font.Color = CLR_DEBIT
        ws.Cells(r, 7).Value = gBalances(i).CreditCount: ws.Cells(r, 7).HorizontalAlignment = xlCenter
        ws.Cells(r, 8).Value = gBalances(i).CreditTotal: ws.Cells(r, 8).NumberFormat = "#,##0"
        ws.Cells(r, 8).Font.Color = CLR_CREDIT
        ws.Cells(r, 9).Value = gBalances(i).ClosingBalance: ws.Cells(r, 9).NumberFormat = "#,##0"
        DataStyle ws, r, 9
        r = r + 1
    Next i
    
    ' 底部導覽連結
    r = r + 1
    Dim links As Variant
    links = Array("日記帳整理", "科目餘額表", "資產負債表", "損益表", "錯誤清單")
    For i = 0 To UBound(links)
        If SheetExists(wb, CStr(links(i))) Then
            ws.Hyperlinks.Add Anchor:=ws.Cells(r, i + 2), Address:="", _
                SubAddress:="'" & links(i) & "'!A1", TextToDisplay:=CStr(links(i))
            ws.Cells(r, i + 2).Font.Color = CLR_LINK: ws.Cells(r, i + 2).Font.Name = FONT_NAME
        End If
    Next i
    
    ws.Columns("A").ColumnWidth = 5: ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 16: ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 8: ws.Columns("F").ColumnWidth = 14
    ws.Columns("G").ColumnWidth = 8: ws.Columns("H").ColumnWidth = 14
    ws.Columns("I").ColumnWidth = 14
    ws.Rows("3:3").AutoFilter
    ActiveWindow.FreezePanes = False
    ws.Activate: ws.Range("A4").Select: ActiveWindow.FreezePanes = True
End Sub

' ========================================
' 日記帳整理
' ========================================
Private Sub WriteJournalSheet(wb As Workbook, period As String)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "日記帳整理"
    
    TitleCell ws, 1, 5, gCompany & " — 日記帳整理", 14
    TitleCell ws, 2, 5, period, 12
    
    Dim headers As Variant
    headers = Array("原始列號", "日期", "傳票號碼", "科目代碼", "科目名稱", "摘要", "借方金額", "貸方金額", "原始科目")
    Dim c As Long
    For c = 1 To 9: ws.Cells(3, c).Value = headers(c - 1): Next c
    HdrStyle ws, 3, 9
    
    Dim r As Long: r = 4
    Dim vIdx As Long: vIdx = 0
    Dim totD As Double, totC As Double: totD = 0: totC = 0
    Dim i As Long
    
    For i = 1 To gEntryCnt
        ' 判斷傳票交替底色
        If gEntries(i).HasOriginalDate Or i = 1 Then vIdx = vIdx + 1
        
        ws.Cells(r, 1).Value = gEntries(i).RowNumber: ws.Cells(r, 1).HorizontalAlignment = xlCenter
        If gEntries(i).hasDate Then ws.Cells(r, 2).Value = FmtROC(gEntries(i).EntryDate)
        ws.Cells(r, 2).HorizontalAlignment = xlCenter
        ws.Cells(r, 3).Value = gEntries(i).voucherNo: ws.Cells(r, 3).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).Value = "'" & gEntries(i).AccountCode: ws.Cells(r, 4).HorizontalAlignment = xlCenter
        ws.Cells(r, 5).Value = gEntries(i).AccountName
        ws.Cells(r, 6).Value = gEntries(i).Summary
        If gEntries(i).DebitAmount <> 0 Then
            ws.Cells(r, 7).Value = gEntries(i).DebitAmount
            ws.Cells(r, 7).Font.Color = CLR_DEBIT
        End If
        ws.Cells(r, 7).NumberFormat = "#,##0": ws.Cells(r, 7).HorizontalAlignment = xlRight
        If gEntries(i).CreditAmount <> 0 Then
            ws.Cells(r, 8).Value = gEntries(i).CreditAmount
            ws.Cells(r, 8).Font.Color = CLR_CREDIT
        End If
        ws.Cells(r, 8).NumberFormat = "#,##0": ws.Cells(r, 8).HorizontalAlignment = xlRight
        If gEntries(i).OriginalAccount <> "" Then
            ws.Cells(r, 9).Value = gEntries(i).OriginalAccount
            ws.Cells(r, 9).Font.Color = CLR_GRAY
        End If
        
        DataStyle ws, r, 9
        If vIdx Mod 2 = 0 Then
            For c = 1 To 9: ws.Cells(r, c).Interior.Color = CLR_ALT_BG: Next c
        End If
        
        totD = totD + gEntries(i).DebitAmount
        totC = totC + gEntries(i).CreditAmount
        r = r + 1
    Next i
    
    ' 合計列
    ws.Cells(r, 6).Value = "合計": ws.Cells(r, 6).HorizontalAlignment = xlRight
    ws.Cells(r, 7).Value = totD: ws.Cells(r, 7).NumberFormat = "#,##0"
    ws.Cells(r, 8).Value = totC: ws.Cells(r, 8).NumberFormat = "#,##0"
    SubStyle ws, r, 9
    
    ws.Columns("A").ColumnWidth = 8: ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 10: ws.Columns("D").ColumnWidth = 10
    ws.Columns("E").ColumnWidth = 14: ws.Columns("F").ColumnWidth = 20
    ws.Columns("G").ColumnWidth = 14: ws.Columns("H").ColumnWidth = 14
    ws.Columns("I").ColumnWidth = 14
    ws.Activate: ws.Range("A4").Select: ActiveWindow.FreezePanes = True
End Sub

' ========================================
' 合併分類帳
' ========================================
Private Sub WriteLedgerSheet(wb As Workbook, period As String, ByRef ledgerRows() As Long)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "合併分類帳"
    
    TitleCell ws, 1, 1, gCompany & " — 合併分類帳（依科目排序）", 14
    TitleCell ws, 2, 1, period, 12
    
    ReDim ledgerRows(1 To IIf(gLedgerCnt > 0, gLedgerCnt, 1))
    
    Dim r As Long: r = 4
    Dim i As Long
    For i = 1 To gLedgerCnt
        ledgerRows(i) = r
        
        ' 科目標題列
        ws.Cells(r, 1).Value = "【" & gLedgers(i).Code & "】" & gLedgers(i).Name
        ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).MergeCells = True
        ws.Cells(r, 1).Font.Name = FONT_NAME: ws.Cells(r, 1).Font.Size = 11
        ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Interior.Color = CLR_ACCT_BG
        ' 回INDEX連結
        ws.Hyperlinks.Add Anchor:=ws.Cells(r, 7), Address:="", _
            SubAddress:="'INDEX'!A1", TextToDisplay:="↑ 回INDEX"
        ws.Cells(r, 7).Font.Color = CLR_LINK: ws.Cells(r, 7).Font.Name = FONT_NAME
        r = r + 1
        
        ' 欄位標題
        Dim lh As Variant
        lh = Array("日期", "傳票號碼", "摘要", "借方金額", "貸方金額", "借/貸", "餘額")
        Dim c As Long
        For c = 1 To 7: ws.Cells(r, c).Value = lh(c - 1): Next c
        HdrStyle ws, r, 7
        r = r + 1
        
        ' 期初餘額列
        ws.Cells(r, 1).Value = "(期初)": ws.Cells(r, 1).HorizontalAlignment = xlCenter
        ws.Cells(r, 3).Value = "結轉金額"
        ws.Cells(r, 6).Value = gLedgers(i).OpeningDirection: ws.Cells(r, 6).HorizontalAlignment = xlCenter
        ws.Cells(r, 7).Value = gLedgers(i).OpeningBalance: ws.Cells(r, 7).NumberFormat = "#,##0"
        DataStyle ws, r, 7
        r = r + 1
        
        ' 明細
        Dim j As Long
        For j = gLedgers(i).LEStart To gLedgers(i).LEStart + gLedgers(i).LECount - 1
            If gLE(j).hasDate Then ws.Cells(r, 1).Value = FmtROC(gLE(j).EntryDate)
            ws.Cells(r, 1).HorizontalAlignment = xlCenter
            ws.Cells(r, 2).Value = gLE(j).voucherNo: ws.Cells(r, 2).HorizontalAlignment = xlCenter
            ws.Cells(r, 3).Value = gLE(j).Summary
            If gLE(j).DebitAmount <> 0 Then
                ws.Cells(r, 4).Value = gLE(j).DebitAmount: ws.Cells(r, 4).Font.Color = CLR_DEBIT
            End If
            ws.Cells(r, 4).NumberFormat = "#,##0": ws.Cells(r, 4).HorizontalAlignment = xlRight
            If gLE(j).CreditAmount <> 0 Then
                ws.Cells(r, 5).Value = gLE(j).CreditAmount: ws.Cells(r, 5).Font.Color = CLR_CREDIT
            End If
            ws.Cells(r, 5).NumberFormat = "#,##0": ws.Cells(r, 5).HorizontalAlignment = xlRight
            ws.Cells(r, 6).Value = gLE(j).BalanceDirection: ws.Cells(r, 6).HorizontalAlignment = xlCenter
            ws.Cells(r, 7).Value = gLE(j).Balance: ws.Cells(r, 7).NumberFormat = "#,##0"
            DataStyle ws, r, 7
            r = r + 1
        Next j
        
        ' 小計列
        ws.Cells(r, 1).Value = "小計"
        ws.Cells(r, 2).Value = "借方 " & gLedgers(i).DebitCount & " 筆"
        ws.Cells(r, 3).Value = "貸方 " & gLedgers(i).CreditCount & " 筆"
        ws.Cells(r, 4).Value = gLedgers(i).DebitTotal: ws.Cells(r, 4).NumberFormat = "#,##0"
        ws.Cells(r, 5).Value = gLedgers(i).CreditTotal: ws.Cells(r, 5).NumberFormat = "#,##0"
        ws.Cells(r, 6).Value = gLedgers(i).ClosingDirection: ws.Cells(r, 6).HorizontalAlignment = xlCenter
        ws.Cells(r, 7).Value = gLedgers(i).ClosingBalance: ws.Cells(r, 7).NumberFormat = "#,##0"
        SubStyle ws, r, 7
        r = r + 2 ' 空白分隔列
    Next i
    
    ws.Columns("A").ColumnWidth = 12: ws.Columns("B").ColumnWidth = 10
    ws.Columns("C").ColumnWidth = 24: ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 14: ws.Columns("F").ColumnWidth = 6
    ws.Columns("G").ColumnWidth = 14
End Sub

' ========================================
' 科目餘額表
' ========================================
Private Sub WriteTrialBalSheet(wb As Workbook, period As String)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "科目餘額表"
    
    TitleCell ws, 1, 3, gCompany & " — 科目餘額表", 14
    TitleCell ws, 2, 3, period, 12
    
    Dim headers As Variant
    headers = Array("No.", "科目代碼", "科目名稱", "類別", "期初餘額", "借方筆數", "本期借方合計", "貸方筆數", "本期貸方合計", "期末餘額")
    Dim c As Long
    For c = 1 To 10: ws.Cells(3, c).Value = headers(c - 1): Next c
    HdrStyle ws, 3, 10
    
    Dim r As Long: r = 4
    Dim catArr As Variant: catArr = Split(CATS, ",")
    Dim catTotals(0 To 4, 0 To 3) As Double ' open, debit, credit, close per category
    Dim grandTotals(0 To 3) As Double
    Dim ci As Long, i As Long, num As Long: num = 0
    
    For ci = 0 To UBound(catArr)
        Dim catName As String: catName = catArr(ci)
        Dim hasCat As Boolean: hasCat = False
        For i = 1 To gBalCnt
            If gBalances(i).Category = catName Then hasCat = True: Exit For
        Next i
        If Not hasCat Then GoTo NxCat
        
        ' 類別標題
        ws.Cells(r, 3).Value = "【" & catName & "】"
        ws.Cells(r, 3).Font.Name = FONT_NAME: ws.Cells(r, 3).Font.Size = 11: ws.Cells(r, 3).Font.Bold = True
        For c = 1 To 10: ws.Cells(r, c).Interior.Color = CLR_CAT_BG: Next c
        r = r + 1
        
        Dim subO As Double, subD As Double, subC As Double, subCl As Double
        subO = 0: subD = 0: subC = 0: subCl = 0
        
        For i = 1 To gBalCnt
            If gBalances(i).Category <> catName Then GoTo NxBal
            num = num + 1
            ws.Cells(r, 1).Value = num: ws.Cells(r, 1).HorizontalAlignment = xlCenter
            ws.Cells(r, 2).Value = "'" & gBalances(i).Code: ws.Cells(r, 2).HorizontalAlignment = xlCenter
            ws.Cells(r, 3).Value = gBalances(i).Name
            ws.Cells(r, 4).Value = gBalances(i).Category: ws.Cells(r, 4).HorizontalAlignment = xlCenter
            ws.Cells(r, 5).Value = gBalances(i).OpeningBalance: ws.Cells(r, 5).NumberFormat = "#,##0"
            ws.Cells(r, 6).Value = gBalances(i).DebitCount: ws.Cells(r, 6).HorizontalAlignment = xlCenter
            ws.Cells(r, 7).Value = gBalances(i).DebitTotal: ws.Cells(r, 7).NumberFormat = "#,##0"
            ws.Cells(r, 7).Font.Color = CLR_DEBIT
            ws.Cells(r, 8).Value = gBalances(i).CreditCount: ws.Cells(r, 8).HorizontalAlignment = xlCenter
            ws.Cells(r, 9).Value = gBalances(i).CreditTotal: ws.Cells(r, 9).NumberFormat = "#,##0"
            ws.Cells(r, 9).Font.Color = CLR_CREDIT
            ws.Cells(r, 10).Value = gBalances(i).ClosingBalance: ws.Cells(r, 10).NumberFormat = "#,##0"
            DataStyle ws, r, 10
            
            subO = subO + gBalances(i).OpeningBalance
            subD = subD + gBalances(i).DebitTotal
            subC = subC + gBalances(i).CreditTotal
            subCl = subCl + gBalances(i).ClosingBalance
            r = r + 1
NxBal:
        Next i
        
        ' 小計
        ws.Cells(r, 3).Value = catName & "小計"
        ws.Cells(r, 5).Value = subO: ws.Cells(r, 5).NumberFormat = "#,##0"
        ws.Cells(r, 7).Value = subD: ws.Cells(r, 7).NumberFormat = "#,##0"
        ws.Cells(r, 9).Value = subC: ws.Cells(r, 9).NumberFormat = "#,##0"
        ws.Cells(r, 10).Value = subCl: ws.Cells(r, 10).NumberFormat = "#,##0"
        SubStyle ws, r, 10
        r = r + 1
        
        catTotals(ci, 0) = subO: catTotals(ci, 1) = subD
        catTotals(ci, 2) = subC: catTotals(ci, 3) = subCl
        grandTotals(0) = grandTotals(0) + subO: grandTotals(1) = grandTotals(1) + subD
        grandTotals(2) = grandTotals(2) + subC: grandTotals(3) = grandTotals(3) + subCl
NxCat:
    Next ci
    
    ' 總計
    ws.Cells(r, 3).Value = "合計"
    ws.Cells(r, 5).Value = grandTotals(0): ws.Cells(r, 5).NumberFormat = "#,##0"
    ws.Cells(r, 7).Value = grandTotals(1): ws.Cells(r, 7).NumberFormat = "#,##0"
    ws.Cells(r, 9).Value = grandTotals(2): ws.Cells(r, 9).NumberFormat = "#,##0"
    ws.Cells(r, 10).Value = grandTotals(3): ws.Cells(r, 10).NumberFormat = "#,##0"
    TotStyle ws, r, 10
    r = r + 1
    
    ' 驗證列
    Dim chk As Double: chk = grandTotals(1) - grandTotals(2)
    ws.Cells(r, 3).Value = "驗證：借方合計 - 貸方合計 = " & Format(chk, "#,##0") & _
        IIf(Abs(chk) < 0.01, " ?", " ? 不平衡！")
    ws.Cells(r, 3).Font.Name = FONT_NAME: ws.Cells(r, 3).Font.Size = 10
    
    ' 底部連結
    r = r + 1
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, 3), Address:="", SubAddress:="'INDEX'!A1", TextToDisplay:="回INDEX"
    ws.Cells(r, 3).Font.Color = CLR_LINK
    
    ws.Columns("A").ColumnWidth = 5: ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 16: ws.Columns("D").ColumnWidth = 8
    ws.Columns("E").ColumnWidth = 14: ws.Columns("F").ColumnWidth = 8
    ws.Columns("G").ColumnWidth = 14: ws.Columns("H").ColumnWidth = 8
    ws.Columns("I").ColumnWidth = 14: ws.Columns("J").ColumnWidth = 14
    ws.Activate: ws.Range("A4").Select: ActiveWindow.FreezePanes = True
End Sub

' ========================================
' 資產負債表
' ========================================
Private Sub WriteBalanceSheet(wb As Workbook, period As String)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "資產負債表"
    
    ' 從 period 取基準日
    Dim baseDate As String: baseDate = ""
    Dim p As Long: p = InStr(period, "至")
    If p > 0 Then baseDate = "民國" & Trim(Mid(period, p + 1)) Else baseDate = period
    
    TitleCell ws, 1, 1, gCompany, 14
    TitleCell ws, 2, 1, "資產負債表", 14
    TitleCell ws, 3, 1, baseDate, 12
    ws.Cells(4, 4).Value = "單位：新台幣元"
    ws.Cells(4, 4).Font.Name = FONT_NAME: ws.Cells(4, 4).Font.Size = 9
    ws.Cells(4, 4).HorizontalAlignment = xlRight
    
    ' 標題
    ws.Cells(5, 1).Value = "資產項目": ws.Cells(5, 2).Value = "金額"
    ws.Cells(5, 3).Value = "負債及權益項目": ws.Cells(5, 4).Value = "金額"
    HdrStyle ws, 5, 4
    
    ' 收集資料
    Dim aRows As Long, lRows As Long
    Dim assetItems() As String, assetAmts() As Double
    Dim liabItems() As String, liabAmts() As Double
    ReDim assetItems(1 To gBalCnt + 10): ReDim assetAmts(1 To gBalCnt + 10)
    ReDim liabItems(1 To gBalCnt + 10): ReDim liabAmts(1 To gBalCnt + 10)
    aRows = 0: lRows = 0
    
    Dim assetTotal As Double, liabTotal As Double, eqTotal As Double
    assetTotal = 0: liabTotal = 0: eqTotal = 0
    Dim incomeTotal As Double, expenseTotal As Double
    incomeTotal = 0: expenseTotal = 0
    
    ' 資產
    Dim i As Long
    aRows = aRows + 1: assetItems(aRows) = "流動資產": assetAmts(aRows) = -999999
    Dim curAssetTot As Double: curAssetTot = 0
    For i = 1 To gBalCnt
        If gBalances(i).Category = "資產" Then
            aRows = aRows + 1
            assetItems(aRows) = "  " & gBalances(i).Name
            assetAmts(aRows) = gBalances(i).ClosingBalance
            assetTotal = assetTotal + gBalances(i).ClosingBalance
        End If
    Next i
    aRows = aRows + 1: assetItems(aRows) = "資產總計": assetAmts(aRows) = assetTotal
    
    ' 負債
    lRows = lRows + 1: liabItems(lRows) = "流動負債": liabAmts(lRows) = -999999
    For i = 1 To gBalCnt
        If gBalances(i).Category = "負債" Then
            lRows = lRows + 1
            liabItems(lRows) = "  " & gBalances(i).Name
            liabAmts(lRows) = gBalances(i).ClosingBalance
            liabTotal = liabTotal + gBalances(i).ClosingBalance
        End If
    Next i
    lRows = lRows + 1: liabItems(lRows) = "流動負債總額": liabAmts(lRows) = liabTotal
    lRows = lRows + 1: liabItems(lRows) = "": liabAmts(lRows) = -999999
    
    ' 權益
    lRows = lRows + 1: liabItems(lRows) = "權益": liabAmts(lRows) = -999999
    For i = 1 To gBalCnt
        If gBalances(i).Category = "權益" Then
            lRows = lRows + 1
            liabItems(lRows) = "  " & gBalances(i).Name
            liabAmts(lRows) = gBalances(i).ClosingBalance
            eqTotal = eqTotal + gBalances(i).ClosingBalance
        End If
    Next i
    
    ' 本期損益
    For i = 1 To gBalCnt
        If gBalances(i).Category = "收入" Then incomeTotal = incomeTotal + gBalances(i).ClosingBalance
        If gBalances(i).Category = "費用" Then expenseTotal = expenseTotal + gBalances(i).ClosingBalance
    Next i
    Dim netIncome As Double: netIncome = incomeTotal - expenseTotal
    lRows = lRows + 1: liabItems(lRows) = "  本期損益": liabAmts(lRows) = netIncome
    eqTotal = eqTotal + netIncome
    lRows = lRows + 1: liabItems(lRows) = "權益總額": liabAmts(lRows) = eqTotal
    lRows = lRows + 1: liabItems(lRows) = "": liabAmts(lRows) = -999999
    lRows = lRows + 1: liabItems(lRows) = "負債及權益總計": liabAmts(lRows) = liabTotal + eqTotal
    
    ' 寫入
    Dim maxRows As Long: maxRows = IIf(aRows > lRows, aRows, lRows)
    Dim r As Long
    For r = 1 To maxRows
        Dim wr As Long: wr = 5 + r
        If r <= aRows Then
            ws.Cells(wr, 1).Value = assetItems(r)
            ws.Cells(wr, 1).Font.Name = FONT_NAME: ws.Cells(wr, 1).Font.Size = 10
            If assetAmts(r) <> -999999 Then
                ws.Cells(wr, 2).Value = assetAmts(r): ws.Cells(wr, 2).NumberFormat = "#,##0"
            End If
            ' 總計列加粗
            If InStr(assetItems(r), "總計") > 0 Or InStr(assetItems(r), "總額") > 0 Then
                ws.Cells(wr, 1).Font.Bold = True: ws.Cells(wr, 2).Font.Bold = True
                ws.Range(ws.Cells(wr, 1), ws.Cells(wr, 2)).Borders(xlEdgeTop).LineStyle = xlContinuous
                ws.Range(ws.Cells(wr, 1), ws.Cells(wr, 2)).Borders(xlEdgeBottom).LineStyle = xlDouble
            End If
        End If
        If r <= lRows Then
            ws.Cells(wr, 3).Value = liabItems(r)
            ws.Cells(wr, 3).Font.Name = FONT_NAME: ws.Cells(wr, 3).Font.Size = 10
            If liabAmts(r) <> -999999 Then
                ws.Cells(wr, 4).Value = liabAmts(r): ws.Cells(wr, 4).NumberFormat = "#,##0"
            End If
            If InStr(liabItems(r), "總計") > 0 Or InStr(liabItems(r), "總額") > 0 Then
                ws.Cells(wr, 3).Font.Bold = True: ws.Cells(wr, 4).Font.Bold = True
                ws.Range(ws.Cells(wr, 3), ws.Cells(wr, 4)).Borders(xlEdgeTop).LineStyle = xlContinuous
                ws.Range(ws.Cells(wr, 3), ws.Cells(wr, 4)).Borders(xlEdgeBottom).LineStyle = xlDouble
            End If
        End If
        ws.Cells(wr, 2).Font.Name = FONT_NAME: ws.Cells(wr, 2).Font.Size = 10
        ws.Cells(wr, 4).Font.Name = FONT_NAME: ws.Cells(wr, 4).Font.Size = 10
    Next r
    
    ws.Columns("A").ColumnWidth = 24: ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 24: ws.Columns("D").ColumnWidth = 16
    
    ' 底部連結
    Dim lr As Long: lr = 5 + maxRows + 2
    ws.Hyperlinks.Add Anchor:=ws.Cells(lr, 1), Address:="", SubAddress:="'INDEX'!A1", TextToDisplay:="回INDEX"
    ws.Cells(lr, 1).Font.Color = CLR_LINK
End Sub

' ========================================
' 損益表
' ========================================
Private Sub WriteIncomeSheet(wb As Workbook, period As String)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "損益表"
    
    TitleCell ws, 1, 1, gCompany, 14
    TitleCell ws, 2, 1, "損益表", 14
    TitleCell ws, 3, 1, period, 12
    ws.Cells(4, 2).Value = "單位：新台幣元"
    ws.Cells(4, 2).Font.Name = FONT_NAME: ws.Cells(4, 2).Font.Size = 9
    ws.Cells(4, 2).HorizontalAlignment = xlRight
    
    ws.Cells(5, 1).Value = "項目": ws.Cells(5, 2).Value = "金額"
    HdrStyle ws, 5, 2
    
    Dim r As Long: r = 6
    Dim i As Long
    Dim incTotal As Double, expTotal As Double
    incTotal = 0: expTotal = 0
    
    ' 營業收入
    ws.Cells(r, 1).Value = "營業收入": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Name = FONT_NAME: ws.Cells(r, 1).Font.Size = 10
    r = r + 1
    For i = 1 To gBalCnt
        If gBalances(i).Category = "收入" Then
            ws.Cells(r, 1).Value = "  " & gBalances(i).Name
            ws.Cells(r, 2).Value = gBalances(i).ClosingBalance: ws.Cells(r, 2).NumberFormat = "#,##0"
            ws.Cells(r, 1).Font.Name = FONT_NAME: ws.Cells(r, 1).Font.Size = 10
            ws.Cells(r, 2).Font.Name = FONT_NAME: ws.Cells(r, 2).Font.Size = 10
            incTotal = incTotal + gBalances(i).ClosingBalance
            r = r + 1
        End If
    Next i
    ws.Cells(r, 1).Value = "營業收入合計": ws.Cells(r, 2).Value = incTotal
    ws.Cells(r, 2).NumberFormat = "#,##0"
    SubStyle ws, r, 2: r = r + 2
    
    ' 營業費用
    ws.Cells(r, 1).Value = "營業費用": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Name = FONT_NAME: ws.Cells(r, 1).Font.Size = 10
    r = r + 1
    For i = 1 To gBalCnt
        If gBalances(i).Category = "費用" Then
            ws.Cells(r, 1).Value = "  " & gBalances(i).Name
            ws.Cells(r, 2).Value = gBalances(i).ClosingBalance: ws.Cells(r, 2).NumberFormat = "#,##0"
            ws.Cells(r, 1).Font.Name = FONT_NAME: ws.Cells(r, 1).Font.Size = 10
            ws.Cells(r, 2).Font.Name = FONT_NAME: ws.Cells(r, 2).Font.Size = 10
            expTotal = expTotal + gBalances(i).ClosingBalance
            r = r + 1
        End If
    Next i
    ws.Cells(r, 1).Value = "營業費用合計": ws.Cells(r, 2).Value = expTotal
    ws.Cells(r, 2).NumberFormat = "#,##0"
    SubStyle ws, r, 2: r = r + 2
    
    ' 淨利
    Dim netInc As Double: netInc = incTotal - expTotal
    ws.Cells(r, 1).Value = IIf(netInc >= 0, "營業淨利", "營業淨損")
    ws.Cells(r, 2).Value = netInc: ws.Cells(r, 2).NumberFormat = "#,##0"
    TotStyle ws, r, 2
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Borders(xlEdgeTop).LineStyle = xlContinuous
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Borders(xlEdgeBottom).LineStyle = xlDouble
    
    ws.Columns("A").ColumnWidth = 30: ws.Columns("B").ColumnWidth = 16
    
    r = r + 2
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, 1), Address:="", SubAddress:="'INDEX'!A1", TextToDisplay:="回INDEX"
    ws.Cells(r, 1).Font.Color = CLR_LINK
End Sub

' ========================================
' 錯誤清單
' ========================================
Private Sub WriteErrorSheet(wb As Workbook)
    Dim ws As Worksheet: Set ws = wb.Sheets.Add
    ws.Name = "錯誤清單"
    
    TitleCell ws, 1, 5, gCompany & " — 匯入檢查 — 錯誤清單", 14
    ws.Cells(2, 5).Value = "執行時間：" & Format(Now, "yyyy/mm/dd hh:nn:ss")
    ws.Cells(2, 5).Font.Name = FONT_NAME: ws.Cells(2, 5).Font.Size = 10
    
    Dim headers As Variant
    headers = Array("錯誤編號", "原始列號", "日期", "科目", "摘要", "錯誤類別", "錯誤說明", "嚴重程度")
    Dim c As Long
    For c = 1 To 8: ws.Cells(3, c).Value = headers(c - 1): Next c
    HdrStyle ws, 3, 8
    
    Dim r As Long: r = 4
    Dim i As Long
    For i = 1 To gErrCnt
        ws.Cells(r, 1).Value = i: ws.Cells(r, 1).HorizontalAlignment = xlCenter
        ws.Cells(r, 2).Value = gErrors(i).RowNumber: ws.Cells(r, 2).HorizontalAlignment = xlCenter
        ws.Cells(r, 3).Value = gErrors(i).DateValue: ws.Cells(r, 3).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).Value = gErrors(i).AccountValue
        ws.Cells(r, 5).Value = gErrors(i).SummaryValue
        ws.Cells(r, 6).Value = gErrors(i).ErrorType: ws.Cells(r, 6).HorizontalAlignment = xlCenter
        ws.Cells(r, 7).Value = gErrors(i).ErrorMessage
        ws.Cells(r, 8).Value = IIf(gErrors(i).Severity = "CRITICAL", "重大", "警告")
        ws.Cells(r, 8).HorizontalAlignment = xlCenter
        DataStyle ws, r, 8
        If gErrors(i).Severity = "CRITICAL" Then
            For c = 1 To 8: ws.Cells(r, c).Interior.Color = CLR_ERR_BG: Next c
            ws.Cells(r, 8).Font.Color = CLR_CREDIT
        Else
            ws.Cells(r, 8).Font.Color = RGB(230, 81, 0)
        End If
        r = r + 1
    Next i
    
    If gErrCnt = 0 Then
        ws.Cells(r, 3).Value = "（無錯誤）"
        ws.Cells(r, 3).Font.Name = FONT_NAME: ws.Cells(r, 3).Font.Size = 10
    End If
    
    ws.Columns("A").ColumnWidth = 8: ws.Columns("B").ColumnWidth = 10
    ws.Columns("C").ColumnWidth = 12: ws.Columns("D").ColumnWidth = 16
    ws.Columns("E").ColumnWidth = 16: ws.Columns("F").ColumnWidth = 12
    ws.Columns("G").ColumnWidth = 40: ws.Columns("H").ColumnWidth = 10
    ws.Activate: ws.Range("A4").Select: ActiveWindow.FreezePanes = True
End Sub
