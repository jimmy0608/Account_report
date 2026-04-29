Option Explicit

' --- 全域資料 ---
Public gAccounts() As TAccountMaster
Public gAccountCnt As Long
Public gAcctDict As Object

Public gMapDict As Object

Public gOpenBals() As TOpeningBalance
Public gOBCnt As Long
Public gOBDict As Object

Public gEntries() As TJournalEntry
Public gEntryCnt As Long

Public gVouchers() As TVoucher
Public gVoucherCnt As Long

Public gErrors() As TValidationError
Public gErrCnt As Long

Public gLedgers() As TAccountLedger
Public gLedgerCnt As Long
Public gLE() As TLedgerEntry
Public gLETotal As Long

Public gBalances() As TAccountBalance
Public gBalCnt As Long

Public gCompany As String
Public gPeriod As String
Public gHasCritical As Boolean

' ========================================
' 主處理流程
' ========================================
' [維護註解] 資料管線：載入主檔 -> 載入期初餘額 -> 解析日記帳 -> 驗證傳票 -> 建立分類帳 -> 計算餘額
' [維護註解] 此程序只整理記憶體資料，輸出 Excel 由 modReport 負責

Public Sub ProcessAllData()
    gEntryCnt = 0: gVoucherCnt = 0: gErrCnt = 0
    gLedgerCnt = 0: gLETotal = 0: gBalCnt = 0
    gHasCritical = False
    
    ReadAccountMaster
    ReadAccountMapping
    ReadOpeningBalances
    ReadAndMapJournal
    GroupVouchers
    ValidateVouchers
    
    Dim i As Long
    For i = 1 To gErrCnt
        If gErrors(i).Severity = "CRITICAL" Then gHasCritical = True: Exit For
    Next i
    
    If Not gHasCritical Then
        BuildLedger
        CalcBalances
    End If
End Sub

' ========================================
' 讀取科目主檔
' ========================================
Private Sub ReadAccountMaster()
    Set gAcctDict = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("科目主檔")
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lr < 2 Then gAccountCnt = 0: ReDim gAccounts(1 To 1): Exit Sub
    ReDim gAccounts(1 To lr - 1): gAccountCnt = 0
    Dim r As Long
    For r = 2 To lr
        If SafeStr(ws.Cells(r, 1).Value) = "" Then GoTo NxA
        gAccountCnt = gAccountCnt + 1
        With gAccounts(gAccountCnt)
            .Code = SafeStr(ws.Cells(r, 1).Value)
            .Name = SafeStr(ws.Cells(r, 2).Value)
            .Category = SafeStr(ws.Cells(r, 3).Value)
            .NormalBalance = SafeStr(ws.Cells(r, 4).Value)
            If IsNumeric(ws.Cells(r, 5).Value) And Not IsEmpty(ws.Cells(r, 5).Value) Then .SortOrder = CLng(ws.Cells(r, 5).Value)
            If .Category = "" Then .Category = InferCat(.Code)
            If .NormalBalance = "" Then .NormalBalance = InferNB(.Code)
        End With
        gAcctDict(gAccounts(gAccountCnt).Code) = gAccountCnt
NxA:
    Next r
End Sub

' ========================================
' 讀取科目對照表
' ========================================
Private Sub ReadAccountMapping()
    Set gMapDict = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Sheets("科目對照表"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim r As Long
    For r = 2 To lr
        Dim oName As String, sCode As String
        oName = SafeStr(ws.Cells(r, 1).Value): sCode = SafeStr(ws.Cells(r, 2).Value)
        If oName <> "" And sCode <> "" Then gMapDict(oName) = sCode
    Next r
End Sub

' ========================================
' 讀取期初餘額
' ========================================
Private Sub ReadOpeningBalances()
    Set gOBDict = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Sheets("期初餘額"): On Error GoTo 0
    If ws Is Nothing Then gOBCnt = 0: Exit Sub
    Dim lr As Long: lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lr < 2 Then gOBCnt = 0: Exit Sub
    ReDim gOpenBals(1 To lr - 1): gOBCnt = 0
    Dim r As Long
    For r = 2 To lr
        If SafeStr(ws.Cells(r, 1).Value) = "" Then GoTo NxOB
        gOBCnt = gOBCnt + 1
        With gOpenBals(gOBCnt)
            .Code = SafeStr(ws.Cells(r, 1).Value)
            Dim amt As Variant: amt = ParseAmt(ws.Cells(r, 3).Value)
' [維護註解] 不能用 IIf(IsNull(amt),0,CDbl(amt))：VBA IIf 會同時計算兩邊，遇到 Null 會噴錯
' [維護註解] 改用 If...Then...Else 明確分支，避免『Null 的使用不正確』

            If IsNull(amt) Then
                .Amount = 0
            Else
                .Amount = CDbl(amt)
            End If
            .Direction = SafeStr(ws.Cells(r, 4).Value)
        End With
        gOBDict(gOpenBals(gOBCnt).Code) = gOBCnt
NxOB:
    Next r
End Sub

' ========================================
' 讀取日記帳 + 科目對照
' ========================================
Private Sub ReadAndMapJournal()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("日記帳")
    gCompany = SafeStr(ws.Cells(1, 1).Value)
    gPeriod = ""
    Dim c As Long
    For c = 1 To 12
        Dim cv As String: cv = SafeStr(ws.Cells(3, c).Value)
        If cv <> "" Then gPeriod = gPeriod & cv
    Next c
    
    ' Find last data row (check columns A,E,F,J,L)
    Dim lr As Long: lr = 4
    Dim cols As Variant: cols = Array(1, 5, 6, 10, 12)
    Dim ci As Long
    For ci = 0 To UBound(cols)
        Dim tmp As Long: tmp = ws.Cells(ws.Rows.Count, cols(ci)).End(xlUp).Row
        If tmp > lr Then lr = tmp
    Next ci
    If lr < 5 Then gEntryCnt = 0: Exit Sub
    
    ReDim gEntries(1 To (lr - 4) * 2): gEntryCnt = 0
    ReDim gErrors(1 To (lr - 4) * 2): gErrCnt = 0
    
    Dim curDate As Date, hasCD As Boolean: hasCD = False
    Dim r As Long
    For r = 5 To lr
        Dim vA As Variant, vC As String, vE As String, vF As String
        Dim vH As String, vJ As Variant, vL As Variant
        vA = ws.Cells(r, 1).Value
        vC = SafeStr(ws.Cells(r, 3).Value)
        vE = SafeStr(ws.Cells(r, 5).Value)
        vF = SafeStr(ws.Cells(r, 6).Value)
        vH = SafeStr(ws.Cells(r, 8).Value)
        vJ = ws.Cells(r, 10).Value
        vL = ws.Cells(r, 12).Value
        
        ' 空白列跳過
        If vE = "" And vF = "" And IsEmpty(vJ) And IsEmpty(vL) Then GoTo NxRow
        If vE = "" And vF = "" Then
            Dim ja As Variant: ja = ParseAmt(vJ)
            Dim la As Variant: la = ParseAmt(vL)
            If IsNull(ja) And IsNull(la) Then GoTo NxRow
        End If
        
        ' 日期繼承
        Dim hasOrigDate As Boolean: hasOrigDate = False
        If Not IsEmpty(vA) And SafeStr(vA) <> "" Then
            Dim pd As Variant: pd = ParseROCDate(vA)
            If Not IsNull(pd) Then
                curDate = CDate(pd): hasCD = True: hasOrigDate = True
            Else
                AddError CStr(r), CStr(vA), vE & vF, vH, "日期錯誤", _
                    "日期「" & CStr(vA) & "」無法解析", "CRITICAL"
            End If
        End If
        
        ' 處理借方（E欄）
        If vE <> "" Then
            Dim dAmt As Variant: dAmt = ParseAmt(vJ)
            If Not IsEmpty(vJ) And Not IsNull(vJ) And SafeStr(vJ) <> "" And IsNull(dAmt) Then
                AddError CStr(r), IIf(hasCD, FmtROC(curDate), ""), vE, vH, _
                    "金額格式錯誤", "借方金額「" & CStr(vJ) & "」不是有效數字", "CRITICAL"
                dAmt = 0
            End If
            If IsNull(dAmt) Then dAmt = 0
            CreateEntry r, curDate, hasCD, hasOrigDate, vC, vE, vH, CDbl(dAmt), 0, "借"
        End If
        
        ' 處理貸方（F欄）
        If vF <> "" Then
            Dim cAmt As Variant: cAmt = ParseAmt(vL)
            If Not IsEmpty(vL) And Not IsNull(vL) And SafeStr(vL) <> "" And IsNull(cAmt) Then
                AddError CStr(r), IIf(hasCD, FmtROC(curDate), ""), vF, vH, _
                    "金額格式錯誤", "貸方金額「" & CStr(vL) & "」不是有效數字", "CRITICAL"
                cAmt = 0
            End If
            If IsNull(cAmt) Then cAmt = 0
            CreateEntry r, curDate, hasCD, hasOrigDate, vC, vF, vH, 0, CDbl(cAmt), "貸"
        End If
NxRow:
    Next r
End Sub

' [維護註解] 建立單筆標準分錄：同時做科目解析與錯誤累積
' [維護註解] 若科目無法對應，會寫入 gErrors 並以 CRITICAL 標記

Private Sub CreateEntry(rowNum As Long, curDate As Date, hasDate As Boolean, _
        hasOrigDate As Boolean, voucherNo As String, acctText As String, _
        Summary As String, dAmt As Double, cAmt As Double, Side As String)
    
    Dim Code As String, aName As String, origAcct As String
    SplitAcctCode acctText, Code, aName
    origAcct = ""
    Dim rCode As String, rName As String
    
    ' 科目解析優先順序
    If gMapDict.Exists(acctText) Then
        ' 全文對照
        rCode = gMapDict(acctText): origAcct = acctText
        If gAcctDict.Exists(rCode) Then rName = gAccounts(gAcctDict(rCode)).Name Else rName = aName
    ElseIf Code <> "" And gAcctDict.Exists(Code) Then
        ' 代碼直接匹配
        rCode = Code: rName = gAccounts(gAcctDict(Code)).Name
        If aName <> "" And aName <> rName Then origAcct = acctText
    ElseIf aName <> "" And gMapDict.Exists(aName) Then
        ' 名稱查對照表
        rCode = gMapDict(aName): origAcct = acctText
        If gAcctDict.Exists(rCode) Then rName = gAccounts(gAcctDict(rCode)).Name Else rName = aName
    Else
        rCode = Code: rName = aName
        If rCode = "" Or Not gAcctDict.Exists(rCode) Then
            AddError CStr(rowNum), IIf(hasDate, FmtROC(curDate), ""), acctText, _
                Summary, "科目不存在", "科目「" & acctText & "」不在科目主檔中，也無對照表對應", "CRITICAL"
        End If
    End If
    
    If origAcct <> "" Then
        AddError CStr(rowNum), IIf(hasDate, FmtROC(curDate), ""), origAcct, _
            Summary, "科目經對照轉換", "科目「" & origAcct & "」已轉換為「" & rCode & " " & rName & "」", "WARNING"
    End If
    
    gEntryCnt = gEntryCnt + 1
    If gEntryCnt > UBound(gEntries) Then ReDim Preserve gEntries(1 To gEntryCnt * 2)
    With gEntries(gEntryCnt)
        .RowNumber = rowNum
        .EntryDate = curDate: .hasDate = hasDate
        .HasOriginalDate = hasOrigDate
        .voucherNo = voucherNo
        .AccountCode = rCode: .AccountName = rName
        .Summary = Summary
        .DebitAmount = dAmt: .CreditAmount = cAmt
        .Side = Side: .OriginalAccount = origAcct
    End With
End Sub

' [維護註解] 集中管理錯誤陣列 gErrors，含防溢位擴容邏輯
' [維護註解] 錯誤分級：CRITICAL 會阻擋完整報表；WARNING 僅提醒

Private Sub AddError(rn As String, dv As String, av As String, sv As String, _
        et As String, em As String, sev As String)
    gErrCnt = gErrCnt + 1
    If gErrCnt > UBound(gErrors) Then ReDim Preserve gErrors(1 To gErrCnt * 2)
    With gErrors(gErrCnt)
        .RowNumber = rn: .DateValue = dv: .AccountValue = av
        .SummaryValue = sv: .ErrorType = et: .ErrorMessage = em: .Severity = sev
    End With
End Sub

' ========================================
' 傳票分組
' ========================================
Private Sub GroupVouchers()
    If gEntryCnt = 0 Then gVoucherCnt = 0: Exit Sub
    ReDim gVouchers(1 To gEntryCnt): gVoucherCnt = 0
    Dim prevRow As Long: prevRow = -1
    Dim i As Long
    For i = 1 To gEntryCnt
        Dim isNew As Boolean: isNew = False
        If gVoucherCnt = 0 Then
            isNew = True
        ElseIf gEntries(i).HasOriginalDate Then
            isNew = True
        ElseIf gEntries(i).RowNumber > prevRow + 2 And gEntries(i).hasDate Then
            isNew = True
        ElseIf gEntries(i).voucherNo <> "" And gVouchers(gVoucherCnt).voucherNo <> "" _
                And gEntries(i).voucherNo <> gVouchers(gVoucherCnt).voucherNo Then
            isNew = True
        End If
        
        If isNew Then
            gVoucherCnt = gVoucherCnt + 1
            With gVouchers(gVoucherCnt)
                .VoucherDate = gEntries(i).EntryDate
                .hasDate = gEntries(i).hasDate
                .voucherNo = gEntries(i).voucherNo
                .StartIdx = i: .EndIdx = i
                .DebitTotal = 0: .CreditTotal = 0
            End With
        Else
            gVouchers(gVoucherCnt).EndIdx = i
        End If
        
        gVouchers(gVoucherCnt).DebitTotal = gVouchers(gVoucherCnt).DebitTotal + gEntries(i).DebitAmount
        gVouchers(gVoucherCnt).CreditTotal = gVouchers(gVoucherCnt).CreditTotal + gEntries(i).CreditAmount
        prevRow = gEntries(i).RowNumber
    Next i
End Sub

' ========================================
' 資料驗證
' ========================================
' [維護註解] 傳票平衡檢核：逐張比對借貸合計，並記錄來源列號範圍
' [維護註解] 此步驟不修正資料，只負責診斷

Private Sub ValidateVouchers()
    Dim v As Long
    For v = 1 To gVoucherCnt
        ' 借貸平衡
        Dim diff As Double: diff = gVouchers(v).DebitTotal - gVouchers(v).CreditTotal
        If Abs(diff) >= 0.01 Then
            Dim rng As String
            rng = CStr(gEntries(gVouchers(v).StartIdx).RowNumber)
            If gVouchers(v).StartIdx <> gVouchers(v).EndIdx Then _
                rng = rng & "~" & CStr(gEntries(gVouchers(v).EndIdx).RowNumber)
            AddError rng, IIf(gVouchers(v).hasDate, FmtROC(gVouchers(v).VoucherDate), ""), _
                "—", "—", "借貸不平", "傳票借方合計 " & Format(gVouchers(v).DebitTotal, "#,##0") & _
                " ≠ 貸方合計 " & Format(gVouchers(v).CreditTotal, "#,##0") & _
                "，差額 " & Format(Abs(diff), "#,##0"), "CRITICAL"
        End If
        
        ' 日期 + 空白摘要
        Dim j As Long
        For j = gVouchers(v).StartIdx To gVouchers(v).EndIdx
            If Not gEntries(j).hasDate Then
                AddError CStr(gEntries(j).RowNumber), "（空白）", _
                    gEntries(j).AccountCode & gEntries(j).AccountName, _
                    gEntries(j).Summary, "日期錯誤", "無法判斷該筆分錄的日期", "CRITICAL"
            End If
            If Trim(gEntries(j).Summary) = "" Then
                AddError CStr(gEntries(j).RowNumber), _
                    IIf(gEntries(j).hasDate, FmtROC(gEntries(j).EntryDate), ""), _
                    gEntries(j).AccountCode & gEntries(j).AccountName, _
                    "（空白）", "空白摘要", "此筆分錄的摘要為空白", "WARNING"
            End If
        Next j
    Next v
End Sub

' ========================================
' 建立分類帳
' ========================================
Private Sub BuildLedger()
    ' 收集所有需要的科目
    Dim needCodes As Object: Set needCodes = CreateObject("Scripting.Dictionary")
    Dim i As Long
    For i = 1 To gOBCnt
        If gAcctDict.Exists(gOpenBals(i).Code) Then needCodes(gOpenBals(i).Code) = True
    Next i
    For i = 1 To gEntryCnt
        If gEntries(i).AccountCode <> "" And gAcctDict.Exists(gEntries(i).AccountCode) Then _
            needCodes(gEntries(i).AccountCode) = True
    Next i
    
    Dim codes As Variant: codes = needCodes.Keys
    gLedgerCnt = needCodes.Count
    If gLedgerCnt = 0 Then Exit Sub
    ReDim gLedgers(1 To gLedgerCnt)
    
    ' 初始化分類帳
    Dim idx As Long: idx = 0
    Dim k As Variant
    For Each k In codes
        idx = idx + 1
        Dim ai As Long: ai = gAcctDict(CStr(k))
        With gLedgers(idx)
            .Code = gAccounts(ai).Code
            .Name = gAccounts(ai).Name
            .Category = gAccounts(ai).Category
            .NormalBalance = gAccounts(ai).NormalBalance
            .SortOrder = gAccounts(ai).SortOrder
            If gOBDict.Exists(.Code) Then
                Dim obi As Long: obi = gOBDict(.Code)
                .OpeningBalance = gOpenBals(obi).Amount
                .OpeningDirection = gOpenBals(obi).Direction
            Else
                .OpeningBalance = 0: .OpeningDirection = .NormalBalance
            End If
            .LEStart = 0: .LECount = 0
        End With
    Next k
    
    ' 排序：sort_order, code
    SortLedgers
    
    ' 建立代碼到分類帳索引的映射
    Dim ldgDict As Object: Set ldgDict = CreateObject("Scripting.Dictionary")
    For i = 1 To gLedgerCnt
        ldgDict(gLedgers(i).Code) = i
    Next i
    
    ' 計算每個科目的分錄數
    Dim eCounts() As Long: ReDim eCounts(1 To gLedgerCnt)
    For i = 1 To gEntryCnt
        If ldgDict.Exists(gEntries(i).AccountCode) Then
            Dim li As Long: li = ldgDict(gEntries(i).AccountCode)
            eCounts(li) = eCounts(li) + 1
        End If
    Next i
    
    ' 分配分類帳明細空間
    gLETotal = 0
    For i = 1 To gLedgerCnt
        gLedgers(i).LEStart = gLETotal + 1
        gLETotal = gLETotal + eCounts(i)
    Next i
    If gLETotal = 0 Then gLETotal = 1
    ReDim gLE(1 To gLETotal)
    
    ' 填入各科目分錄（先收集再排序）
    Dim tmpEntries() As Long
    Dim tmpCounts() As Long: ReDim tmpCounts(1 To gLedgerCnt)
    
    For i = 1 To gEntryCnt
        If ldgDict.Exists(gEntries(i).AccountCode) Then
            li = ldgDict(gEntries(i).AccountCode)
            tmpCounts(li) = tmpCounts(li) + 1
            Dim pos As Long: pos = gLedgers(li).LEStart + tmpCounts(li) - 1
            With gLE(pos)
                .EntryDate = gEntries(i).EntryDate
                .hasDate = gEntries(i).hasDate
                .voucherNo = gEntries(i).voucherNo
                .Summary = gEntries(i).Summary
                .DebitAmount = gEntries(i).DebitAmount
                .CreditAmount = gEntries(i).CreditAmount
            End With
        End If
    Next i
    
    ' 計算每個科目的餘額
    For i = 1 To gLedgerCnt
        gLedgers(i).LECount = tmpCounts(i)
        Dim isDebitN As Boolean: isDebitN = IsDebitCat(gLedgers(i).Category)
        Dim bal As Double
        bal = ToSignedBal(gLedgers(i).OpeningBalance, gLedgers(i).OpeningDirection, gLedgers(i).NormalBalance)
        Dim dc As Long, dt As Double, cc As Long, ct As Double
        dc = 0: dt = 0: cc = 0: ct = 0
        
        Dim j As Long
        For j = gLedgers(i).LEStart To gLedgers(i).LEStart + gLedgers(i).LECount - 1
            If gLE(j).DebitAmount > 0 Then dc = dc + 1: dt = dt + gLE(j).DebitAmount
            If gLE(j).CreditAmount > 0 Then cc = cc + 1: ct = ct + gLE(j).CreditAmount
            If isDebitN Then
                bal = bal + gLE(j).DebitAmount - gLE(j).CreditAmount
            Else
                bal = bal + gLE(j).CreditAmount - gLE(j).DebitAmount
            End If
            gLE(j).Balance = Abs(bal)
            If isDebitN Then
                gLE(j).BalanceDirection = IIf(bal >= 0, "借", "貸")
            Else
                gLE(j).BalanceDirection = IIf(bal >= 0, "貸", "借")
            End If
        Next j
        
        gLedgers(i).DebitCount = dc: gLedgers(i).DebitTotal = dt
        gLedgers(i).CreditCount = cc: gLedgers(i).CreditTotal = ct
        
        Dim closing As Double
        closing = ToSignedBal(gLedgers(i).OpeningBalance, gLedgers(i).OpeningDirection, gLedgers(i).NormalBalance)
        If isDebitN Then closing = closing + dt - ct Else closing = closing + ct - dt
        gLedgers(i).ClosingBalance = Abs(closing)
        gLedgers(i).ClosingDirection = IIf(closing >= 0, gLedgers(i).NormalBalance, _
            IIf(gLedgers(i).NormalBalance = "借", "貸", "借"))
    Next i
End Sub

Private Function ToSignedBal(amt As Double, dir As String, nb As String) As Double
    ToSignedBal = IIf(dir = nb, amt, -amt)
End Function

Private Sub SortLedgers()
    ' Bubble sort by (SortOrder, Code)
    Dim i As Long, j As Long, swapped As Boolean
    Dim tmp As TAccountLedger
    For i = 1 To gLedgerCnt - 1
        swapped = False
        For j = 1 To gLedgerCnt - i
            If gLedgers(j).SortOrder > gLedgers(j + 1).SortOrder Or _
               (gLedgers(j).SortOrder = gLedgers(j + 1).SortOrder And gLedgers(j).Code > gLedgers(j + 1).Code) Then
                tmp = gLedgers(j): gLedgers(j) = gLedgers(j + 1): gLedgers(j + 1) = tmp
                swapped = True
            End If
        Next j
        If Not swapped Then Exit For
    Next i
End Sub

' ========================================
' 計算科目餘額
' ========================================
Private Sub CalcBalances()
    gBalCnt = gLedgerCnt
    If gBalCnt = 0 Then Exit Sub
    ReDim gBalances(1 To gBalCnt)
    Dim i As Long
    For i = 1 To gLedgerCnt
        With gBalances(i)
            .Code = gLedgers(i).Code
            .Name = gLedgers(i).Name
            .Category = gLedgers(i).Category
            .SortOrder = gLedgers(i).SortOrder
            Dim isD As Boolean: isD = IsDebitCat(.Category)
            .OpeningBalance = IIf(gLedgers(i).OpeningDirection = gLedgers(i).NormalBalance, _
                gLedgers(i).OpeningBalance, -gLedgers(i).OpeningBalance)
            .DebitCount = gLedgers(i).DebitCount
            .DebitTotal = gLedgers(i).DebitTotal
            .CreditCount = gLedgers(i).CreditCount
            .CreditTotal = gLedgers(i).CreditTotal
            Dim clBal As Double
            clBal = ToSignedBal(gLedgers(i).ClosingBalance, gLedgers(i).ClosingDirection, gLedgers(i).NormalBalance)
            .ClosingBalance = clBal
        End With
    Next i
End Sub
