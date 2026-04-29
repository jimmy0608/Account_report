Option Explicit

' === 科目主檔 ===
Public Type TAccountMaster
    Code As String
    Name As String
    Category As String
    NormalBalance As String
    SortOrder As Long
End Type

' === 期初餘額 ===
Public Type TOpeningBalance
    Code As String
    Amount As Double
    Direction As String
End Type

' === 日記帳分錄（標準化後）===
Public Type TJournalEntry
    RowNumber As Long
    EntryDate As Date
    hasDate As Boolean
    voucherNo As String
    AccountCode As String
    AccountName As String
    Summary As String
    DebitAmount As Double
    CreditAmount As Double
    Side As String
    OriginalAccount As String
    HasOriginalDate As Boolean
End Type

' === 傳票 ===
Public Type TVoucher
    VoucherDate As Date
    hasDate As Boolean
    voucherNo As String
    StartIdx As Long
    EndIdx As Long
    DebitTotal As Double
    CreditTotal As Double
End Type

' === 驗證錯誤 ===
Public Type TValidationError
    RowNumber As String
    DateValue As String
    AccountValue As String
    SummaryValue As String
    ErrorType As String
    ErrorMessage As String
    Severity As String
End Type

' === 分類帳明細 ===
Public Type TLedgerEntry
    EntryDate As Date
    hasDate As Boolean
    voucherNo As String
    Summary As String
    DebitAmount As Double
    CreditAmount As Double
    Balance As Double
    BalanceDirection As String
End Type

' === 科目分類帳 ===
Public Type TAccountLedger
    Code As String
    Name As String
    Category As String
    NormalBalance As String
    OpeningBalance As Double
    OpeningDirection As String
    SortOrder As Long
    LEStart As Long
    LECount As Long
    DebitCount As Long
    DebitTotal As Double
    CreditCount As Long
    CreditTotal As Double
    ClosingBalance As Double
    ClosingDirection As String
End Type

' === 科目餘額 ===
Public Type TAccountBalance
    Code As String
    Name As String
    Category As String
    SortOrder As Long
    OpeningBalance As Double
    DebitCount As Long
    DebitTotal As Double
    CreditCount As Long
    CreditTotal As Double
    ClosingBalance As Double
End Type

' -------------------------------------------------------
' 工具函數
' -------------------------------------------------------

Public Function ParseROCDate(ByVal v As Variant) As Variant
    ' 回傳 Date 或 Null
    If IsEmpty(v) Or IsNull(v) Then ParseROCDate = Null: Exit Function
    If VarType(v) = vbDate Then
        If Year(CDate(v)) >= 1911 Then ParseROCDate = CDate(v): Exit Function
    End If
    If IsDate(v) And Not IsEmpty(v) Then
        Dim d As Date: d = CDate(v)
        If Year(d) >= 1911 Then ParseROCDate = d: Exit Function
    End If
    Dim s As String: s = Trim(CStr(v))
    If Len(s) = 0 Then ParseROCDate = Null: Exit Function
    Dim parts() As String
    If InStr(s, "/") > 0 Then
        parts = Split(s, "/")
        On Error GoTo PFail
        Dim yr As Long
        If UBound(parts) = 2 Then
            yr = CLng(parts(0)): If yr < 1000 Then yr = yr + 1911
            ParseROCDate = DateSerial(yr, CLng(parts(1)), CLng(parts(2)))
            Exit Function
        ElseIf UBound(parts) = 1 And Len(parts(1)) = 4 Then
            yr = CLng(parts(0)): If yr < 1000 Then yr = yr + 1911
            ParseROCDate = DateSerial(yr, CLng(Left(parts(1), 2)), CLng(Right(parts(1), 2)))
            Exit Function
        End If
    End If
PFail:
    ParseROCDate = Null
End Function

Public Function FmtROC(d As Date) As String
    FmtROC = CStr(Year(d) - 1911) & "/" & Format(Month(d), "00") & "/" & Format(Day(d), "00")
End Function

Public Sub SplitAcctCode(ByVal text As String, ByRef Code As String, ByRef accName As String)
    text = Trim(text): Code = "": accName = ""
    If Len(text) = 0 Then Exit Sub
    Dim i As Long, c As String
    For i = 1 To Len(text)
        c = Mid(text, i, 1)
        If (c >= "0" And c <= "9") Or (c >= "A" And c <= "Z") Or (c >= "a" And c <= "z") Then
            Code = Code & c
        Else: Exit For
        End If
    Next i
    If Len(Code) > 0 Then accName = Trim(Mid(text, Len(Code) + 1)) Else accName = text
End Sub

Public Function ParseAmt(ByVal v As Variant) As Variant
    If IsEmpty(v) Or IsNull(v) Then ParseAmt = Null: Exit Function
    If IsNumeric(v) Then ParseAmt = CDbl(v): Exit Function
    Dim s As String: s = Trim(CStr(v))
    If Len(s) = 0 Then ParseAmt = Null: Exit Function
    s = Replace(Replace(Replace(s, ",", ""), " ", ""), Chr(12288), "")
    If Left(s, 1) = "(" And Right(s, 1) = ")" Then s = "-" & Mid(s, 2, Len(s) - 2)
    If IsNumeric(s) Then ParseAmt = CDbl(s) Else ParseAmt = Null
End Function

Public Function InferCat(ByVal Code As String) As String
    If Len(Code) = 0 Then InferCat = "": Exit Function
    Select Case Left(Code, 1)
        Case "1": InferCat = "資產"
        Case "2": InferCat = "負債"
        Case "3": InferCat = "權益"
        Case "4": InferCat = "收入"
        Case "5", "6", "7", "8", "9": InferCat = "費用"
        Case Else: InferCat = ""
    End Select
End Function

Public Function InferNB(ByVal Code As String) As String
    Select Case Left(Code, 1)
        Case "1": InferNB = "借"
        Case "2", "3", "4": InferNB = "貸"
        Case Else: InferNB = "借"
    End Select
End Function

Public Function IsDebitCat(ByVal cat As String) As Boolean
    IsDebitCat = (cat = "資產" Or cat = "費用")
End Function

Public Function SafeStr(v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then SafeStr = "" Else SafeStr = Trim(CStr(v))
End Function