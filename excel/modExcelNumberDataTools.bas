Attribute VB_Name = "modExcelNumberDataTools"
Option Explicit

' ==============================================================================
' RinExcel Fix v3.1.1 - Tien Ich So, O Tinh & UDF (100% Multi-Line Safe VBA)
' ==============================================================================

Public Sub Ribbon_Superscript(control As IRibbonControl)
    ExcelNum_ToggleSuperscript
End Sub

Public Sub Ribbon_Subscript(control As IRibbonControl)
    ExcelNum_ToggleSubscript
End Sub

Public Sub Ribbon_ExReadMoney(control As IRibbonControl)
    ExcelNum_ReadMoneyVND
End Sub

Public Sub Ribbon_HideValues(control As IRibbonControl)
    ExcelNum_ToggleHideValues
End Sub

Public Sub Ribbon_HideZeros(control As IRibbonControl)
    ExcelNum_ToggleHideZeros
End Sub

Public Sub Ribbon_HighlightDup(control As IRibbonControl)
    ExcelNum_HighlightDuplicates
End Sub

Public Sub Ribbon_RemoveDup(control As IRibbonControl)
    ExcelNum_RemoveDuplicates
End Sub

Public Sub Ribbon_ToggleFilter(control As IRibbonControl)
    ExcelNum_ToggleAutoFilter
End Sub

Public Sub Ribbon_FilterColor(control As IRibbonControl)
    ExcelNum_FilterByActiveColor
End Sub

Public Sub Ribbon_ClearFilter(control As IRibbonControl)
    ExcelNum_ClearAllFilters
End Sub

Public Sub Ribbon_SumBold(control As IRibbonControl)
    ExcelNum_SumByBold
End Sub

Public Sub Ribbon_SumItalic(control As IRibbonControl)
    ExcelNum_SumByItalic
End Sub

Public Sub Ribbon_SumColor(control As IRibbonControl)
    ExcelNum_SumByActiveColor
End Sub

Public Sub Ribbon_Crosshair(control As IRibbonControl)
    ExcelNum_HighlightCrosshair
End Sub

Public Sub Ribbon_ClearCrosshair(control As IRibbonControl)
    ExcelNum_ClearCrosshair
End Sub

Public Sub Ribbon_FmtVND(control As IRibbonControl)
    ExcelNum_QuickFmtVND
End Sub

Public Sub Ribbon_FmtDecimal(control As IRibbonControl)
    ExcelNum_QuickFmtDecimal
End Sub

Public Sub Ribbon_FmtDateVN(control As IRibbonControl)
    ExcelNum_QuickFmtDateVN
End Sub

Public Sub Ribbon_FmtPercent(control As IRibbonControl)
    ExcelNum_QuickFmtPercent
End Sub

Public Sub ExcelNum_ToggleSuperscript()
    Dim rng As Range
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set rng = Selection
    On Error Resume Next
    If rng.Cells(1, 1).Font.Superscript = True Then
        rng.Font.Superscript = False
    Else
        rng.Font.Subscript = False
        rng.Font.Superscript = True
    End If
    On Error GoTo 0
End Sub

Public Sub ExcelNum_ToggleSubscript()
    Dim rng As Range
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set rng = Selection
    On Error Resume Next
    If rng.Cells(1, 1).Font.Subscript = True Then
        rng.Font.Subscript = False
    Else
        rng.Font.Superscript = False
        rng.Font.Subscript = True
    End If
    On Error GoTo 0
End Sub

Public Function DocSoVND(ByVal numVal As Variant) As String
    On Error GoTo ErrUdf
    If IsError(numVal) Or IsEmpty(numVal) Then
        DocSoVND = ""
        Exit Function
    End If
    DocSoVND = ExReadMoneyVND(CStr(numVal))
    Exit Function
ErrUdf:
    DocSoVND = ""
End Function

Public Sub ExcelNum_ReadMoneyVND()
    Dim c As Range
    Dim rawStr As String
    Dim readTxt As String
    Dim ans As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set c = Selection.Cells(1, 1)

    If Not IsError(c.Value) And Not IsEmpty(c.Value) Then
        rawStr = Trim$(CStr(c.Value))
    End If
    If Len(rawStr) = 0 Then
        rawStr = Trim$(InputBox("Nhap so tien VND can doc:", "RinExcel Fix - Doc So VND", ""))
        If Len(rawStr) = 0 Then
            Exit Sub
        End If
    End If

    readTxt = ExReadMoneyVND(rawStr)
    If Len(readTxt) = 0 Then
        MsgBoxUni Unesc("\u00D4 \u0111ang ch\u1ECDn kh\u00F4ng ch\u1EE9a s\u1ED1 ti\u1EC1n h\u1EE3p l\u1EC7!"), 48, APP_NAME
        Exit Sub
    End If

    ans = MsgBoxUni( _
        Unesc("S\u1ED1 ti\u1EC1n: ") & rawStr & vbCrLf & _
        Unesc("B\u1EB1ng ch\u1EEF: ") & readTxt & vbCrLf & vbCrLf & _
        Unesc("\u2022 YES: Ch\u00E8n c\u00F4ng th\u1EE9c =DocSoVND(") & c.Address(False, False) & Unesc(") v\u00E0o \u00F4 b\u00EAn ph\u1EA3i.") & vbCrLf & _
        Unesc("\u2022 NO: Ch\u00E8n tr\u1EF1c ti\u1EBFp chu\u1ED7i ch\u1EEF v\u00E0o \u00F4 b\u00EAn ph\u1EA3i.") & vbCrLf & _
        Unesc("\u2022 CANCEL: Ch\u1EC9 xem, kh\u00F4ng ch\u00E8n."), _
        35, Unesc("RinExcel Fix - \u0110\u1ECDc S\u1ED1 Ti\u1EC1n VND"))

    If ans = 6 Then
        c.Offset(0, 1).Formula = "=DocSoVND(" & c.Address(False, False) & ")"
    ElseIf ans = 7 Then
        c.Offset(0, 1).Value = readTxt
    End If
End Sub

Public Function ExReadMoneyVND(ByVal rawInput As String) As String
    Dim s As String
    Dim isNeg As Boolean
    Dim intPart As String
    Dim decPart As String
    Dim pComma As Long
    Dim pDot As Long
    Dim i As Long
    Dim ch As String
    Dim cleanInt As String
    Dim cleanDec As String
    Dim res As String

    s = Trim$(rawInput)
    If Len(s) = 0 Then
        Exit Function
    End If
    If Left$(s, 1) = "-" Then
        isNeg = True
        s = Mid$(s, 2)
    End If
    If IsNumeric(s) Then
        s = Format$(CDbl(s), "0.##")
    End If

    s = Replace(s, " ", "")
    s = Replace(s, "VND", "", 1, -1, vbTextCompare)
    s = Replace(s, ChrW$(273), "")

    pComma = InStrRev(s, ",")
    pDot = InStrRev(s, ".")
    If pComma > 0 And pDot > 0 Then
        If pComma > pDot Then
            intPart = Replace(Left$(s, pComma - 1), ".", "")
            decPart = Mid$(s, pComma + 1)
        Else
            intPart = Replace(Left$(s, pDot - 1), ",", "")
            decPart = Mid$(s, pDot + 1)
        End If
    ElseIf pComma > 0 Then
        If Len(s) - pComma = 3 Then
            intPart = Replace(s, ",", "")
        Else
            intPart = Left$(s, pComma - 1)
            decPart = Mid$(s, pComma + 1)
        End If
    ElseIf pDot > 0 Then
        If Len(s) - pDot = 3 Then
            intPart = Replace(s, ".", "")
        Else
            intPart = Left$(s, pDot - 1)
            decPart = Mid$(s, pDot + 1)
        End If
    Else
        intPart = s
    End If

    For i = 1 To Len(intPart)
        ch = Mid$(intPart, i, 1)
        If ch >= "0" And ch <= "9" Then
            cleanInt = cleanInt & ch
        End If
    Next i
    For i = 1 To Len(decPart)
        ch = Mid$(decPart, i, 1)
        If ch >= "0" And ch <= "9" Then
            cleanDec = cleanDec & ch
        End If
    Next i

    Do While Len(cleanInt) > 1 And Left$(cleanInt, 1) = "0"
        cleanInt = Mid$(cleanInt, 2)
    Loop
    Do While Len(cleanDec) > 0 And Right$(cleanDec, 1) = "0"
        cleanDec = Left$(cleanDec, Len(cleanDec) - 1)
    Loop
    If Len(cleanInt) = 0 Then
        Exit Function
    End If

    If cleanInt = "0" Then
        res = Unesc("kh\u00F4ng")
    Else
        res = ExReadIntDigitsVN(cleanInt)
    End If
    If Len(cleanDec) > 0 Then
        res = res & " " & Unesc("ph\u1EA9y") & " " & ExReadIntDigitsVN(cleanDec)
    End If
    If isNeg Then
        res = Unesc("\u00E2m") & " " & res
    End If

    res = Trim$(res)
    If Len(res) > 0 Then
        res = ExVnToUpper(Left$(res, 1)) & Mid$(res, 2) & " " & Unesc("\u0111\u1ED3ng ch\u1EB5n.")
        If Len(cleanDec) > 0 Then
            res = Replace(res, Unesc("\u0111\u1ED3ng ch\u1EB5n."), Unesc("\u0111\u1ED3ng."))
        End If
    End If
    ExReadMoneyVND = res
End Function

Private Function ExReadIntDigitsVN(ByVal digits As String) As String
    Dim units() As String
    Dim nLen As Long
    Dim gCount As Long
    Dim gIdx As Long
    Dim uPos As Long
    Dim padded As String
    Dim grp As String
    Dim grpText As String
    Dim res As String
    Dim unitName As String
    Dim isFirst As Boolean

    units = Split(Unesc("|ngh\u00ECn|tri\u1EC7u|t\u1EF7|ngh\u00ECn t\u1EF7|tri\u1EC7u t\u1EF7"), "|")
    nLen = Len(digits)
    gCount = (nLen + 2) \ 3
    padded = String$(gCount * 3 - nLen, "0") & digits

    res = ""
    isFirst = True
    For gIdx = 1 To gCount
        grp = Mid$(padded, (gIdx - 1) * 3 + 1, 3)
        If grp <> "000" Then
            grpText = ExReadThreeDigitsVN(grp, Not isFirst)
            uPos = gCount - gIdx
            If uPos <= UBound(units) Then
                unitName = units(uPos)
            Else
                unitName = Unesc("t\u1EF7")
            End If
            If Len(res) > 0 Then
                res = res & " "
            End If
            res = res & grpText
            If Len(unitName) > 0 Then
                res = res & " " & unitName
            End If
            isFirst = False
        End If
    Next gIdx
    ExReadIntDigitsVN = Trim$(res)
End Function

Private Function ExReadThreeDigitsVN(ByVal g As String, ByVal readZeroHundred As Boolean) As String
    Dim d() As String
    Dim h As Long
    Dim t As Long
    Dim u As Long
    Dim res As String

    d = Split(Unesc("kh\u00F4ng|m\u1ED9t|hai|ba|b\u1ED1n|n\u0103m|s\u00E1u|b\u1EA3y|t\u00E1m|ch\u00EDn"), "|")
    h = CLng(Left$(g, 1))
    t = CLng(Mid$(g, 2, 1))
    u = CLng(Right$(g, 1))
    res = ""

    If h > 0 Or readZeroHundred Then
        res = d(h) & " " & Unesc("tr\u0103m")
    End If
    If t = 0 Then
        If u > 0 Then
            If Len(res) > 0 Then
                res = res & " " & Unesc("l\u1EBB") & " "
            End If
            res = res & d(u)
        End If
    ElseIf t = 1 Then
        If Len(res) > 0 Then
            res = res & " "
        End If
        res = res & Unesc("m\u01B0\u1EDDi")
        If u = 5 Then
            res = res & " " & Unesc("l\u0103m")
        ElseIf u > 0 Then
            res = res & " " & d(u)
        End If
    Else
        If Len(res) > 0 Then
            res = res & " "
        End If
        res = res & d(t) & " " & Unesc("m\u01B0\u01A1i")
        If u = 1 Then
            res = res & " " & Unesc("m\u1ED1t")
        ElseIf u = 4 Then
            res = res & " " & Unesc("t\u01B0")
        ElseIf u = 5 Then
            res = res & " " & Unesc("l\u0103m")
        ElseIf u > 0 Then
            res = res & " " & d(u)
        End If
    End If
    ExReadThreeDigitsVN = Trim$(res)
End Function

Public Sub ExcelNum_ToggleHideValues()
    Dim rng As Range
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set rng = Selection
    On Error Resume Next
    If CStr(rng.Cells(1, 1).NumberFormat) = ";;;" Then
        rng.NumberFormat = "General"
    Else
        rng.NumberFormat = ";;;"
    End If
    On Error GoTo 0
End Sub

Public Sub ExcelNum_ToggleHideZeros()
    If ActiveWindow Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    ActiveWindow.DisplayZeros = Not ActiveWindow.DisplayZeros
    If ActiveWindow.DisplayZeros Then
        MsgBoxUni Unesc("\u0110\u00E3 b\u1EADt HI\u1EC2N TH\u1ECA c\u00E1c \u00F4 c\u00F3 gi\u00E1 tr\u1ECB b\u1EB1ng 0 tr\u00EAn trang t\u00EDnh hi\u1EC7n t\u1EA1i."), 64, APP_NAME
    Else
        MsgBoxUni Unesc("\u0110\u00E3 \u1EA8N hi\u1EC3n th\u1ECB c\u00E1c \u00F4 c\u00F3 gi\u00E1 tr\u1ECB b\u1EB1ng 0 tr\u00EAn trang t\u00EDnh hi\u1EC7n t\u1EA1i."), 64, APP_NAME
    End If
    On Error GoTo 0
End Sub

Public Sub ExcelNum_HighlightDuplicates()
    Dim ws As Worksheet
    Dim rng As Range
    Dim c As Range
    Dim counts As Object
    Dim k As String
    Dim dupCnt As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If

    Set ws = ActiveSheet
    Set rng = Application.Intersect(Selection, ws.UsedRange)
    If rng Is Nothing Then
        Set rng = Selection
    End If

    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = 1

    For Each c In rng.Cells
        If Not IsError(c.Value) And Not IsEmpty(c.Value) Then
            k = Trim$(CStr(c.Value))
            If Len(k) > 0 Then
                If counts.Exists(k) Then
                    counts(k) = CLng(counts(k)) + 1
                Else
                    counts(k) = 1
                End If
            End If
        End If
    Next c

    Application.ScreenUpdating = False
    dupCnt = 0
    For Each c In rng.Cells
        If Not IsError(c.Value) And Not IsEmpty(c.Value) Then
            k = Trim$(CStr(c.Value))
            If Len(k) > 0 Then
                If CLng(counts(k)) > 1 Then
                    c.Interior.Color = RGB(255, 224, 224)
                    dupCnt = dupCnt + 1
                End If
            End If
        End If
    Next c
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("\u0110\u00E3 t\u00F4 m\u00E0u h\u1ED3ng nh\u1EA1t ") & dupCnt & Unesc(" \u00F4 c\u00F3 gi\u00E1 tr\u1ECB tr\u00F9ng nhau!"), 64, APP_NAME
End Sub

Public Sub ExcelNum_RemoveDuplicates()
    Dim rng As Range
    Dim cols() As Variant
    Dim i As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set rng = Selection
    If rng.Rows.Count < 2 Then
        MsgBoxUni Unesc("Vui l\u00F2ng b\u00F4i \u0111en v\u00F9ng b\u1EA3ng (t\u1EEB 2 d\u00F2ng tr\u1EDF l\u00EAn) c\u1EA7n x\u00F3a d\u00F2ng tr\u00F9ng!"), 48, APP_NAME
        Exit Sub
    End If
    If MsgBoxUni(Unesc("X\u00F3a c\u00E1c d\u00F2ng tr\u00F9ng l\u1EB7p trong v\u00F9ng ") & rng.Address(False, False) & "?", 36, APP_NAME) <> 6 Then
        Exit Sub
    End If

    ReDim cols(1 To rng.Columns.Count)
    For i = 1 To rng.Columns.Count
        cols(i) = i
    Next i

    On Error GoTo ErrDup
    rng.RemoveDuplicates Columns:=(cols), Header:=0
    MsgBoxUni Unesc("\u0110\u00E3 x\u00F3a xong c\u00E1c d\u00F2ng tr\u00F9ng l\u1EB7p!"), 64, APP_NAME
    Exit Sub

ErrDup:
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi x\u00F3a tr\u00F9ng l\u1EB7p: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelNum_ToggleAutoFilter()
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    On Error Resume Next
    If ActiveSheet.AutoFilterMode Then
        ActiveSheet.AutoFilterMode = False
    Else
        If TypeOf Selection Is Range Then
            Selection.AutoFilter
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub ExcelNum_FilterByActiveColor()
    Dim ws As Worksheet
    Dim c As Range
    Dim tbl As Range
    Dim relCol As Long
    Dim targetColor As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    Set c = Selection.Cells(1, 1)

    On Error GoTo ErrFlt
    targetColor = c.DisplayFormat.Interior.Color
    Set tbl = c.CurrentRegion
    If tbl.Rows.Count < 2 Then
        MsgBoxUni Unesc("H\u00E3y \u0111\u1EB7t con tr\u1ECF v\u00E0o 1 \u00F4 c\u00F3 m\u00E0u trong b\u1EA3ng d\u1EEF li\u1EC7u r\u1ED3i b\u1EA5m L\u1ECDc theo m\u00E0u!"), 48, APP_NAME
        Exit Sub
    End If
    relCol = c.Column - tbl.Column + 1
    If Not ws.AutoFilterMode Then
        tbl.AutoFilter
    End If
    If c.DisplayFormat.Interior.ColorIndex = xlNone Then
        tbl.AutoFilter Field:=relCol, Operator:=9
    Else
        tbl.AutoFilter Field:=relCol, Criteria1:=targetColor, Operator:=8
    End If
    Exit Sub

ErrFlt:
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 l\u1ECDc theo m\u00E0u t\u1EA1i \u00F4 n\u00E0y: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelNum_ClearAllFilters()
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    On Error Resume Next
    If ActiveSheet.FilterMode Then
        ActiveSheet.ShowAllData
    End If
    On Error GoTo 0
End Sub

Public Function CongTheoMau(ByVal dataRng As Range, ByVal colorSampleCell As Range) As Double
    Dim c As Range
    Dim targetCol As Long
    Dim total As Double

    Application.Volatile
    On Error GoTo ErrSumC
    targetCol = colorSampleCell.Cells(1, 1).Interior.Color
    total = 0#
    For Each c In dataRng.Cells
        If c.Interior.Color = targetCol Then
            If IsNumeric(c.Value) And Not IsEmpty(c.Value) And Not IsError(c.Value) Then
                total = total + CDbl(c.Value)
            End If
        End If
    Next c
    CongTheoMau = total
    Exit Function

ErrSumC:
    CongTheoMau = 0#
End Function

Public Function DemTheoMau(ByVal dataRng As Range, ByVal colorSampleCell As Range) As Long
    Dim c As Range
    Dim targetCol As Long
    Dim cnt As Long

    Application.Volatile
    On Error GoTo ErrCntC
    targetCol = colorSampleCell.Cells(1, 1).Interior.Color
    cnt = 0
    For Each c In dataRng.Cells
        If c.Interior.Color = targetCol Then
            cnt = cnt + 1
        End If
    Next c
    DemTheoMau = cnt
    Exit Function

ErrCntC:
    DemTheoMau = 0
End Function

Public Function CongTheoDinhDang(ByVal dataRng As Range, Optional ByVal styleCode As String = "B") As Double
    Dim c As Range
    Dim codeU As String
    Dim matched As Boolean
    Dim total As Double

    Application.Volatile
    On Error GoTo ErrSumF
    codeU = UCase$(Trim$(styleCode))
    total = 0#
    For Each c In dataRng.Cells
        matched = False
        Select Case codeU
            Case "I"
                matched = (c.Font.Italic = True)
            Case "U"
                matched = (c.Font.Underline <> -4142)
            Case Else
                matched = (c.Font.Bold = True)
        End Select
        If matched And IsNumeric(c.Value) And Not IsEmpty(c.Value) And Not IsError(c.Value) Then
            total = total + CDbl(c.Value)
        End If
    Next c
    CongTheoDinhDang = total
    Exit Function

ErrSumF:
    CongTheoDinhDang = 0#
End Function

Public Sub ExcelNum_SumByActiveColor()
    Dim rng As Range
    Dim c As Range
    Dim targetColor As Long
    Dim total As Double
    Dim cnt As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    Set rng = Selection
    targetColor = ActiveCell.DisplayFormat.Interior.Color
    total = 0#
    cnt = 0

    For Each c In rng.Cells
        If c.DisplayFormat.Interior.Color = targetColor Then
            cnt = cnt + 1
            If IsNumeric(c.Value) And Not IsEmpty(c.Value) And Not IsError(c.Value) Then
                total = total + CDbl(c.Value)
            End If
        End If
    Next c

    MsgBoxUni _
        Unesc("K\u1EBET QU\u1EA2 C\u1ED8NG & \u0110\u1EBEM THEO M\u00C0U \u00D4 (") & ActiveCell.Address(False, False) & "):" & vbCrLf & vbCrLf & _
        Unesc("\u2022 T\u1ED5ng gi\u00E1 tr\u1ECB: ") & Format$(total, "#,##0.##") & vbCrLf & _
        Unesc("\u2022 S\u1ED1 \u00F4 c\u00F9ng m\u00E0u: ") & cnt & vbCrLf & vbCrLf & _
        Unesc("M\u1EB9o: G\u00F5 =CongTheoMau(v\u00F9ng, \u00F4M\u1EABu) ho\u1EB7c =DemTheoMau(v\u00F9ng, \u00F4M\u1EABu)!"), _
        64, Unesc("RinExcel Fix - C\u1ED9ng Theo M\u00E0u S\u1EAFc")
End Sub

Public Sub ExcelNum_SumByBold()
    ShowSumByFormatDialog "B", Unesc("Ch\u1EEF In \u0110\u1EADm (Bold)")
End Sub

Public Sub ExcelNum_SumByItalic()
    ShowSumByFormatDialog "I", Unesc("Ch\u1EEF In Nghi\u00EAng (Italic)")
End Sub

Private Sub ShowSumByFormatDialog(ByVal fmtCode As String, ByVal labelVN As String)
    Dim total As Double
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    total = CongTheoDinhDang(Selection, fmtCode)
    MsgBoxUni _
        Unesc("T\u1ED5ng c\u00E1c \u00F4 \u0111\u1ECBnh d\u1EA1ng ") & labelVN & Unesc(" trong v\u00F9ng ") & Selection.Address(False, False) & ":" & vbCrLf & vbCrLf & _
        Unesc("\u2022 K\u1EBFt qu\u1EA3: ") & Format$(total, "#,##0.##") & vbCrLf & vbCrLf & _
        Unesc("M\u1EB9o: G\u00F5 =CongTheoDinhDang(") & Selection.Address(False, False) & ", """ & fmtCode & """)", _
        64, Unesc("RinExcel Fix - C\u1ED9ng Theo \u0110\u1ECBnh D\u1EA1ng")
End Sub

Public Sub ExcelNum_HighlightCrosshair()
    Dim ws As Worksheet
    Dim ur As Range
    Dim r As Long
    Dim c As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        Exit Sub
    End If
    Set ur = ws.UsedRange
    r = ActiveCell.Row
    c = ActiveCell.Column

    On Error Resume Next
    Application.ScreenUpdating = False
    ws.Range(ws.Cells(r, ur.Column), ws.Cells(r, ur.Column + ur.Columns.Count - 1)).Interior.Color = RGB(255, 248, 220)
    ws.Range(ws.Cells(ur.Row, c), ws.Cells(ur.Row + ur.Rows.Count - 1, c)).Interior.Color = RGB(255, 248, 220)
    ActiveCell.Interior.Color = RGB(255, 230, 153)
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

Public Sub ExcelNum_ClearCrosshair()
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    If ActiveSheet.ProtectContents Then
        Exit Sub
    End If
    On Error Resume Next
    ActiveSheet.UsedRange.Interior.ColorIndex = xlNone
    On Error GoTo 0
End Sub

Public Sub ExcelNum_QuickFmtVND()
    ApplyQuickNumFmt "#,##0"
End Sub

Public Sub ExcelNum_QuickFmtDecimal()
    ApplyQuickNumFmt "#,##0.00"
End Sub

Public Sub ExcelNum_QuickFmtDateVN()
    ApplyQuickNumFmt "dd/mm/yyyy"
End Sub

Public Sub ExcelNum_QuickFmtPercent()
    ApplyQuickNumFmt "0.00%"
End Sub

Private Sub ApplyQuickNumFmt(ByVal fmtStr As String)
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    On Error Resume Next
    Selection.NumberFormat = fmtStr
    On Error GoTo 0
End Sub
