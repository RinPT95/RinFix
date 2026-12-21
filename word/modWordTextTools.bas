Attribute VB_Name = "modWordTextTools"
Option Explicit

' ==============================================================================
' RinWord Fix v3.1.1 - Bo Cong Cu Van Ban Tieng Viet (100% Multi-Line Safe VBA)
' ==============================================================================

Private Const WD_CASE_UPPER As Long = 1
Private Const WD_CASE_LOWER As Long = 2
Private Const WD_CASE_SENTENCE As Long = 3
Private Const WD_CASE_TITLE As Long = 4

Public Sub Ribbon_UniCaseUpper(control As IRibbonControl)
    WordText_ChangeCaseUpper
End Sub

Public Sub Ribbon_UniCaseLower(control As IRibbonControl)
    WordText_ChangeCaseLower
End Sub

Public Sub Ribbon_UniCaseSentence(control As IRibbonControl)
    WordText_ChangeCaseSentence
End Sub

Public Sub Ribbon_UniCaseTitle(control As IRibbonControl)
    WordText_ChangeCaseTitle
End Sub

Public Sub Ribbon_ConvTcvn3Uni(control As IRibbonControl)
    WordText_Tcvn3ToUnicode
End Sub

Public Sub Ribbon_ConvVniUni(control As IRibbonControl)
    WordText_VniToUnicode
End Sub

Public Sub Ribbon_ConvUniTcvn3(control As IRibbonControl)
    WordText_UnicodeToTcvn3
End Sub

Public Sub Ribbon_ConvUniVni(control As IRibbonControl)
    WordText_UnicodeToVni
End Sub

Public Sub Ribbon_WordReadMoney(control As IRibbonControl)
    WordText_ReadMoneyVND
End Sub

Public Sub Ribbon_DateDongNai(control As IRibbonControl)
    WordText_InsertDateDongNai
End Sub

Public Sub Ribbon_DateVN(control As IRibbonControl)
    WordText_InsertDateVN
End Sub

Public Sub Ribbon_DateShort(control As IRibbonControl)
    WordText_InsertDateShort
End Sub

Private Function GetVnLowerTable() As String
    Dim s As String
    s = Unesc("\u00E0\u00E1\u1EA3\u00E3\u1EA1\u0103\u1EB1\u1EAF\u1EB3\u1EB5\u1EB7\u00E2\u1EA7\u1EA5\u1EA9\u1EAB\u1EAD\u00E8")
    s = s & Unesc("\u00E9\u1EBB\u1EBD\u1EB9\u00EA\u1EC1\u1EBF\u1EC3\u1EC5\u1EC7\u00EC\u00ED\u1EC9\u0129\u1ECB\u00F2\u00F3\u1ECF")
    s = s & Unesc("\u00F5\u1ECD\u00F4\u1ED3\u1ED1\u1ED5\u1ED7\u1ED9\u01A1\u1EDD\u1EDB\u1EDF\u1EE1\u1EE3\u00F9\u00FA\u1EE7\u0169")
    s = s & Unesc("\u1EE5\u01B0\u1EEB\u1EE9\u1EED\u1EEF\u1EF1\u1EF3\u00FD\u1EF7\u1EF9\u1EF5\u0111")
    GetVnLowerTable = s
End Function

Private Function GetVnUpperTable() As String
    Dim s As String
    s = Unesc("\u00C0\u00C1\u1EA2\u00C3\u1EA0\u0102\u1EB0\u1EAE\u1EB2\u1EB4\u1EB6\u00C2\u1EA6\u1EA4\u1EA8\u1EAA\u1EAC\u00C8")
    s = s & Unesc("\u00C9\u1EBA\u1EBC\u1EB8\u00CA\u1EC0\u1EBE\u1EC2\u1EC4\u1EC6\u00CC\u00CD\u1EC8\u0128\u1ECA\u00D2\u00D3\u1ECE")
    s = s & Unesc("\u00D5\u1ECC\u00D4\u1ED2\u1ED0\u1ED4\u1ED6\u1ED8\u01A0\u1EDC\u1EDA\u1EDE\u1EE0\u1EE2\u00D9\u00DA\u1EE6\u0168")
    s = s & Unesc("\u1EE4\u01AF\u1EEA\u1EE8\u1EEC\u1EEE\u1EF0\u1EF2\u00DD\u1EF6\u1EF8\u1EF4\u0110")
    GetVnUpperTable = s
End Function

Private Function GetTcvn3LowerTable() As String
    Dim s As String
    s = Unesc("\u00B5\u00B8\u00B6\u00B7\u00B9\u00A8\u00BB\u00BE\u00BC\u00BD\u00C6\u00A9\u00C7\u00CA\u00C8\u00C9\u00CB\u00CC")
    s = s & Unesc("\u00D0\u00CE\u00CF\u00D1\u00AA\u00D2\u00D5\u00D3\u00D4\u00D6\u00D7\u00DD\u00D8\u00DC\u00DE\u00DF\u00E3\u00E1")
    s = s & Unesc("\u00E2\u00E4\u00AB\u00E5\u00E8\u00E6\u00E7\u00E9\u00AC\u00EA\u00ED\u00EB\u00EC\u00EE\u00EF\u00F3\u00F1\u00F2")
    s = s & Unesc("\u00F4\u00AD\u00F5\u00F8\u00F6\u00F7\u00F9\u00FA\u00FD\u00FB\u00FC\u00FE\u00AE")
    GetTcvn3LowerTable = s
End Function

Private Function GetVniUniPipeTable() As String
    Dim s As String
    s = Unesc("\u1EB1|\u1EAF|\u1EB3|\u1EB5|\u1EB7|\u1EA7|\u1EA5|\u1EA9|\u1EAB|\u1EAD|\u1EC1|\u1EBF|")
    s = s & Unesc("\u1EC3|\u1EC5|\u1EC7|\u1ED3|\u1ED1|\u1ED5|\u1ED7|\u1ED9|\u1EDD|\u1EDB|\u1EDF|\u1EE1|")
    s = s & Unesc("\u1EE3|\u1EEB|\u1EE9|\u1EED|\u1EEF|\u1EF1|\u00E0|\u00E1|\u1EA3|\u00E3|\u1EA1|\u0103|")
    s = s & Unesc("\u00E2|\u00E8|\u00E9|\u1EBB|\u1EBD|\u1EB9|\u00EA|\u00F2|\u00F3|\u1ECF|\u00F5|\u1ECD|")
    s = s & Unesc("\u00F4|\u00F9|\u00FA|\u1EE7|\u0169|\u1EE5|\u1EF3|\u00FD|\u1EF7|\u1EF9|\u1EF5|\u1EB0|")
    s = s & Unesc("\u1EAE|\u1EB2|\u1EB4|\u1EB6|\u1EA6|\u1EA4|\u1EA8|\u1EAA|\u1EAC|\u1EC0|\u1EBE|\u1EC2|")
    s = s & Unesc("\u1EC4|\u1EC6|\u1ED2|\u1ED0|\u1ED4|\u1ED6|\u1ED8|\u1EDC|\u1EDA|\u1EDE|\u1EE0|\u1EE2|")
    s = s & Unesc("\u1EEA|\u1EE8|\u1EEC|\u1EEE|\u1EF0|\u00C0|\u00C1|\u1EA2|\u00C3|\u1EA0|\u0102|\u00C2|")
    s = s & Unesc("\u00C8|\u00C9|\u1EBA|\u1EBC|\u1EB8|\u00CA|\u00D2|\u00D3|\u1ECE|\u00D5|\u1ECC|\u00D4|")
    s = s & Unesc("\u00D9|\u00DA|\u1EE6|\u0168|\u1EE4|\u1EF2|\u00DD|\u1EF6|\u1EF8|\u1EF4|\u00EC|\u00ED|")
    s = s & Unesc("\u1EC9|\u0129|\u1ECB|\u01A1|\u01B0|\u0111|\u00CC|\u00CD|\u1EC8|\u0128|\u1ECA|\u01A0|")
    s = s & Unesc("\u01AF|\u0110")
    GetVniUniPipeTable = s
End Function

Private Function GetVniEncPipeTable() As String
    Dim s As String
    s = Unesc("a\u00E8|a\u00E9|a\u00FA|a\u00FC|a\u00EB|a\u00E0|a\u00E1|a\u00E5|")
    s = s & Unesc("a\u00E3|a\u00E4|e\u00E0|e\u00E1|e\u00E5|e\u00E3|e\u00E4|o\u00E0|")
    s = s & Unesc("o\u00E1|o\u00E5|o\u00E3|o\u00E4|\u00F4\u00F8|\u00F4\u00F9|\u00F4\u00FB|\u00F4\u00F5|")
    s = s & Unesc("\u00F4\u00EF|\u00F6\u00F8|\u00F6\u00F9|\u00F6\u00FB|\u00F6\u00F5|\u00F6\u00EF|a\u00F8|a\u00F9|")
    s = s & Unesc("a\u00FB|a\u00F5|a\u00EF|a\u00EA|a\u00E2|e\u00F8|e\u00F9|e\u00FB|")
    s = s & Unesc("e\u00F5|e\u00EF|e\u00E2|o\u00F8|o\u00F9|o\u00FB|o\u00F5|o\u00EF|")
    s = s & Unesc("o\u00E2|u\u00F8|u\u00F9|u\u00FB|u\u00F5|u\u00EF|y\u00F8|y\u00F9|")
    s = s & Unesc("y\u00FB|y\u00F5|y\u00EE|A\u00C8|A\u00C9|A\u00DA|A\u00DC|A\u00CB|")
    s = s & Unesc("A\u00C0|A\u00C1|A\u00C5|A\u00C3|A\u00C4|E\u00C0|E\u00C1|E\u00C5|")
    s = s & Unesc("E\u00C3|E\u00C4|O\u00C0|O\u00C1|O\u00C5|O\u00C3|O\u00C4|\u00D4\u00D8|")
    s = s & Unesc("\u00D4\u00D9|\u00D4\u00DB|\u00D4\u00D5|\u00D4\u00CF|\u00D6\u00D8|\u00D6\u00D9|\u00D6\u00DB|\u00D6\u00D5|")
    s = s & Unesc("\u00D6\u00CF|A\u00D8|A\u00D9|A\u00DB|A\u00D5|A\u00CF|A\u00CA|A\u00C2|")
    s = s & Unesc("E\u00D8|E\u00D9|E\u00DB|E\u00D5|E\u00CF|E\u00C2|O\u00D8|O\u00D9|")
    s = s & Unesc("O\u00DB|O\u00D5|O\u00CF|O\u00C2|U\u00D8|U\u00D9|U\u00DB|U\u00D5|")
    s = s & Unesc("U\u00CF|Y\u00D8|Y\u00D9|Y\u00DB|Y\u00D5|Y\u00CE|\u00EC|\u00ED|\u00E6|")
    s = s & Unesc("\u00F3|\u00F2|\u00F4|\u00F6|\u00F1|\u00CC|\u00CD|\u00C6|\u00D3|\u00D2|\u00D4|\u00D6|")
    s = s & Unesc("\u00D1")
    GetVniEncPipeTable = s
End Function

Public Sub WordText_ChangeCaseUpper()
    ApplyWordUniCase WD_CASE_UPPER
End Sub

Public Sub WordText_ChangeCaseLower()
    ApplyWordUniCase WD_CASE_LOWER
End Sub

Public Sub WordText_ChangeCaseSentence()
    ApplyWordUniCase WD_CASE_SENTENCE
End Sub

Public Sub WordText_ChangeCaseTitle()
    ApplyWordUniCase WD_CASE_TITLE
End Sub

Private Sub ApplyWordUniCase(ByVal mode As Long)
    Dim doc As Document
    Dim rng As Range
    Dim p As Paragraph
    Dim subRng As Range
    Dim newTxt As String
    Dim origTxt As String

    If Documents.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi \u0111\u1ED5i ch\u1EEF HOA/th\u01B0\u1EDDng!"), 48, APP_NAME
        Exit Sub
    End If
    Set doc = ActiveDocument

    If Selection.Type = 1 Then
        If MsgBoxUni(Unesc("B\u1EA1n ch\u01B0a b\u00F4i \u0111en \u0111o\u1EA1n v\u0103n b\u1EA3n n\u00E0o. \u0110\u1ED5i ki\u1EC3u ch\u1EEF cho TO\u00C0N B\u1ED8 v\u0103n b\u1EA3n?"), 36, APP_NAME) <> 6 Then
            Exit Sub
        End If
        Set rng = doc.Content
    Else
        Set rng = Selection.Range
    End If

    On Error GoTo ErrCase
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Uni Change Case"
    Application.ScreenUpdating = False

    If rng.Paragraphs.Count <= 1 Then
        ReplaceRangeTextSafe rng, TransformVnCase(GetRangeCleanText(rng), mode)
    Else
        For Each p In rng.Paragraphs
            Set subRng = p.Range.Duplicate
            If subRng.Start < rng.Start Then
                subRng.Start = rng.Start
            End If
            If subRng.End > rng.End Then
                subRng.End = rng.End
            End If
            If subRng.End > subRng.Start Then
                origTxt = GetRangeCleanText(subRng)
                If Len(origTxt) > 0 Then
                    newTxt = TransformVnCase(origTxt, mode)
                    If StrComp(origTxt, newTxt, vbBinaryCompare) <> 0 Then
                        ReplaceRangeTextSafe subRng, newTxt
                    End If
                End If
            End If
        Next p
    End If

    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    Exit Sub

ErrCase:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi chuy\u1EC3n \u0111\u1ED5i HOA/th\u01B0\u1EDDng: ") & Err.Description, 48, APP_NAME
End Sub

Private Function GetRangeCleanText(ByVal rng As Range) As String
    Dim t As String
    t = rng.Text
    Do While Len(t) > 0
        If Right$(t, 1) = Chr$(13) Or Right$(t, 1) = Chr$(7) Then
            t = Left$(t, Len(t) - 1)
        Else
            Exit Do
        End If
    Loop
    GetRangeCleanText = t
End Function

Private Sub ReplaceRangeTextSafe(ByVal rng As Range, ByVal newTxt As String)
    Dim r As Range
    Dim lastCh As String
    Set r = rng.Duplicate
    Do While r.End > r.Start
        lastCh = r.Characters(r.Characters.Count).Text
        If lastCh = Chr$(13) Or lastCh = Chr$(7) Then
            r.End = r.End - 1
        Else
            Exit Do
        End If
    Loop
    If r.End > r.Start Then
        r.Text = newTxt
    End If
End Sub

Public Function VnToUpper(ByVal s As String) As String
    Dim loStr As String
    Dim upStr As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    loStr = GetVnLowerTable()
    upStr = GetVnUpperTable()
    res = UCase$(s)
    For i = 1 To Len(res)
        ch = Mid$(res, i, 1)
        p = InStr(1, loStr, ch, vbBinaryCompare)
        If p > 0 Then
            Mid$(res, i, 1) = Mid$(upStr, p, 1)
        End If
    Next i
    VnToUpper = res
End Function

Public Function VnToLower(ByVal s As String) As String
    Dim loStr As String
    Dim upStr As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    loStr = GetVnLowerTable()
    upStr = GetVnUpperTable()
    res = LCase$(s)
    For i = 1 To Len(res)
        ch = Mid$(res, i, 1)
        p = InStr(1, upStr, ch, vbBinaryCompare)
        If p > 0 Then
            Mid$(res, i, 1) = Mid$(loStr, p, 1)
        End If
    Next i
    VnToLower = res
End Function

Public Function TransformVnCase(ByVal s As String, ByVal mode As Long) As String
    Dim res As String
    Dim ch As String
    Dim i As Long
    Dim capNext As Boolean

    If Len(s) = 0 Then
        Exit Function
    End If

    Select Case mode
        Case WD_CASE_UPPER
            TransformVnCase = VnToUpper(s)
        Case WD_CASE_LOWER
            TransformVnCase = VnToLower(s)
        Case WD_CASE_SENTENCE
            res = VnToLower(s)
            capNext = True
            For i = 1 To Len(res)
                ch = Mid$(res, i, 1)
                If capNext And IsVnLetter(ch) Then
                    Mid$(res, i, 1) = VnToUpper(ch)
                    capNext = False
                ElseIf ch = "." Or ch = "!" Or ch = "?" Or ch = vbLf Or ch = Chr$(13) Or ch = Chr$(11) Then
                    capNext = True
                ElseIf IsVnLetter(ch) Or (ch >= "0" And ch <= "9") Then
                    capNext = False
                End If
            Next i
            TransformVnCase = res
        Case WD_CASE_TITLE
            res = VnToLower(s)
            capNext = True
            For i = 1 To Len(res)
                ch = Mid$(res, i, 1)
                If capNext And IsVnLetter(ch) Then
                    Mid$(res, i, 1) = VnToUpper(ch)
                    capNext = False
                ElseIf ch = " " Or ch = vbTab Or ch = "-" Or ch = "/" Or ch = "(" Or ch = "[" Or ch = """" Or ch = vbLf Or ch = Chr$(13) Then
                    capNext = True
                Else
                    capNext = False
                End If
            Next i
            TransformVnCase = res
        Case Else
            TransformVnCase = s
    End Select
End Function

Private Function IsVnLetter(ByVal ch As String) As Boolean
    If (ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z") Then
        IsVnLetter = True
        Exit Function
    End If
    If InStr(1, GetVnLowerTable(), ch, vbBinaryCompare) > 0 Then
        IsVnLetter = True
    ElseIf InStr(1, GetVnUpperTable(), ch, vbBinaryCompare) > 0 Then
        IsVnLetter = True
    Else
        IsVnLetter = False
    End If
End Function

Public Sub WordText_Tcvn3ToUnicode()
    ConvertWordSelectionEncoding 1
End Sub

Public Sub WordText_VniToUnicode()
    ConvertWordSelectionEncoding 2
End Sub

Public Sub WordText_UnicodeToTcvn3()
    ConvertWordSelectionEncoding 3
End Sub

Public Sub WordText_UnicodeToVni()
    ConvertWordSelectionEncoding 4
End Sub

Private Sub ConvertWordSelectionEncoding(ByVal convMode As Long)
    Dim doc As Document
    Dim rng As Range
    Dim p As Paragraph
    Dim subRng As Range
    Dim targetFont As String
    Dim origTxt As String
    Dim newTxt As String
    Dim countDone As Long

    If Documents.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi chuy\u1EC3n m\u00E3 font!"), 48, APP_NAME
        Exit Sub
    End If
    Set doc = ActiveDocument

    If Selection.Type = 1 Then
        If MsgBoxUni(Unesc("B\u1EA1n ch\u01B0a b\u00F4i \u0111en v\u00F9ng ch\u1EEF. Chuy\u1EC3n m\u00E3 font cho TO\u00C0N B\u1ED8 t\u00E0i li\u1EC7u?"), 36, APP_NAME) <> 6 Then
            Exit Sub
        End If
        Set rng = doc.Content
    Else
        Set rng = Selection.Range
    End If

    Select Case convMode
        Case 1, 2
            targetFont = "Times New Roman"
        Case 3
            targetFont = ".VnTime"
        Case 4
            targetFont = "VNI-Times"
    End Select

    On Error GoTo ErrConv
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Chuyen Ma Font"
    Application.ScreenUpdating = False

    countDone = 0
    For Each p In rng.Paragraphs
        Set subRng = p.Range.Duplicate
        If subRng.Start < rng.Start Then
            subRng.Start = rng.Start
        End If
        If subRng.End > rng.End Then
            subRng.End = rng.End
        End If
        If subRng.End > subRng.Start Then
            origTxt = GetRangeCleanText(subRng)
            If Len(origTxt) > 0 Then
                Select Case convMode
                    Case 1
                        newTxt = ConvertTcvn3ToUnicode(origTxt)
                    Case 2
                        newTxt = ConvertVniToUnicode(origTxt)
                    Case 3
                        newTxt = ConvertUnicodeToTcvn3(origTxt)
                    Case 4
                        newTxt = ConvertUnicodeToVni(origTxt)
                End Select
                ReplaceRangeTextSafe subRng, newTxt
                subRng.Font.Name = targetFont
                countDone = countDone + 1
            End If
        End If
    Next p

    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    MsgBoxUni _
        Unesc("\u0110\u00E3 chuy\u1EC3n m\u00E3 v\u00E0 \u0111\u1ED3ng b\u1ED9 ph\u00F4ng ch\u1EEF '") & targetFont & _
        Unesc("' cho ") & countDone & Unesc(" \u0111o\u1EA1n v\u0103n b\u1EA3n! (Nh\u1EA5n Ctrl + Z \u0111\u1EC3 ho\u00E0n t\u00E1c)"), _
        64, Unesc("RinWord Fix - Chuy\u1EC3n M\u00E3 Font")
    Exit Sub

ErrConv:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi chuy\u1EC3n m\u00E3 font: ") & Err.Description, 48, APP_NAME
End Sub

Public Function ConvertTcvn3ToUnicode(ByVal s As String) As String
    Dim tcLo As String
    Dim uniLo As String
    Dim tcUp As String
    Dim uniUp As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    tcLo = GetTcvn3LowerTable()
    uniLo = GetVnLowerTable()
    tcUp = Unesc("\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7")
    uniUp = Unesc("\u0102\u00C2\u00CA\u00D4\u01A0\u01AF\u0110")

    res = s
    For i = 1 To Len(res)
        ch = Mid$(res, i, 1)
        p = InStr(1, tcLo, ch, vbBinaryCompare)
        If p > 0 Then
            Mid$(res, i, 1) = Mid$(uniLo, p, 1)
        Else
            p = InStr(1, tcUp, ch, vbBinaryCompare)
            If p > 0 Then
                Mid$(res, i, 1) = Mid$(uniUp, p, 1)
            End If
        End If
    Next i
    ConvertTcvn3ToUnicode = res
End Function

Public Function ConvertUnicodeToTcvn3(ByVal s As String) As String
    Dim tcLo As String
    Dim uniLo As String
    Dim uniUpAll As String
    Dim tcUp As String
    Dim uniUp7 As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    tcLo = GetTcvn3LowerTable()
    uniLo = GetVnLowerTable()
    uniUpAll = GetVnUpperTable()
    tcUp = Unesc("\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7")
    uniUp7 = Unesc("\u0102\u00C2\u00CA\u00D4\u01A0\u01AF\u0110")

    res = s
    For i = 1 To Len(res)
        ch = Mid$(res, i, 1)
        p = InStr(1, uniUp7, ch, vbBinaryCompare)
        If p > 0 Then
            Mid$(res, i, 1) = Mid$(tcUp, p, 1)
        Else
            p = InStr(1, uniLo, ch, vbBinaryCompare)
            If p > 0 Then
                Mid$(res, i, 1) = Mid$(tcLo, p, 1)
            Else
                p = InStr(1, uniUpAll, ch, vbBinaryCompare)
                If p > 0 Then
                    Mid$(res, i, 1) = Mid$(tcLo, p, 1)
                End If
            End If
        End If
    Next i
    ConvertUnicodeToTcvn3 = res
End Function

Public Function ConvertVniToUnicode(ByVal s As String) As String
    Dim dict As Object
    Dim arrU() As String
    Dim arrV() As String
    Dim i As Long
    Dim n As Long
    Dim outCnt As Long
    Dim outParts() As String
    Dim twoCh As String
    Dim oneCh As String

    If Len(s) = 0 Then
        Exit Function
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 0
    arrU = Split(GetVniUniPipeTable(), "|")
    arrV = Split(GetVniEncPipeTable(), "|")
    For i = LBound(arrV) To UBound(arrV)
        dict(arrV(i)) = arrU(i)
    Next i

    n = Len(s)
    ReDim outParts(1 To n)
    outCnt = 0
    i = 1
    Do While i <= n
        outCnt = outCnt + 1
        If i < n Then
            twoCh = Mid$(s, i, 2)
            If dict.Exists(twoCh) Then
                outParts(outCnt) = dict(twoCh)
                i = i + 2
                GoTo NextVniChar
            End If
        End If
        oneCh = Mid$(s, i, 1)
        If dict.Exists(oneCh) Then
            outParts(outCnt) = dict(oneCh)
        Else
            outParts(outCnt) = oneCh
        End If
        i = i + 1
NextVniChar:
    Loop
    ReDim Preserve outParts(1 To outCnt)
    ConvertVniToUnicode = Join(outParts, "")
End Function

Public Function ConvertUnicodeToVni(ByVal s As String) As String
    Dim dict As Object
    Dim arrU() As String
    Dim arrV() As String
    Dim i As Long
    Dim n As Long
    Dim outParts() As String
    Dim ch As String

    If Len(s) = 0 Then
        Exit Function
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 0
    arrU = Split(GetVniUniPipeTable(), "|")
    arrV = Split(GetVniEncPipeTable(), "|")
    For i = LBound(arrU) To UBound(arrU)
        dict(arrU(i)) = arrV(i)
    Next i

    n = Len(s)
    ReDim outParts(1 To n)
    For i = 1 To n
        ch = Mid$(s, i, 1)
        If dict.Exists(ch) Then
            outParts(i) = dict(ch)
        Else
            outParts(i) = ch
        End If
    Next i
    ConvertUnicodeToVni = Join(outParts, "")
End Function

Public Sub WordText_ReadMoneyVND()
    Dim rawStr As String
    Dim readTxt As String
    Dim ans As Long

    If Documents.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi s\u1EED d\u1EE5ng \u0110\u1ECDc s\u1ED1 VND!"), 48, APP_NAME
        Exit Sub
    End If

    rawStr = Trim$(GetRangeCleanText(Selection.Range))
    If Len(rawStr) = 0 Or Not HasDigits(rawStr) Then
        rawStr = Trim$(InputBox("Nhap so tien VND can doc (vi du: 1.250.500.000):", "RinWord Fix - Doc So VND", ""))
        If Len(rawStr) = 0 Then
            Exit Sub
        End If
    End If

    readTxt = ReadVietnameseMoneyVND(rawStr)
    If Len(readTxt) = 0 Then
        MsgBoxUni Unesc("Kh\u00F4ng nh\u1EADn di\u1EC7n \u0111\u01B0\u1EE3c s\u1ED1 ti\u1EC1n h\u1EE3p l\u1EC7 t\u1EEB: '") & rawStr & "'", 48, APP_NAME
        Exit Sub
    End If

    ans = MsgBoxUni( _
        Unesc("S\u1ED1 ti\u1EC1n: ") & rawStr & vbCrLf & _
        Unesc("B\u1EB1ng ch\u1EEF: ") & readTxt & vbCrLf & vbCrLf & _
        Unesc("\u2022 YES: Ch\u00E8n ti\u1EBFp ngay sau con tr\u1ECF d\u1EA1ng ' (B\u1EB1ng ch\u1EEF: ...)'") & vbCrLf & _
        Unesc("\u2022 NO: Ch\u1EC9 ch\u00E8n d\u00F2ng ch\u1EEF \u0111\u1ECDc s\u1ED1 (kh\u00F4ng c\u00F3 ngo\u1EB7c).") & vbCrLf & _
        Unesc("\u2022 CANCEL: \u0110\u00F3ng l\u1EA1i kh\u00F4ng ch\u00E8n."), _
        35, Unesc("RinWord Fix - \u0110\u1ECDc S\u1ED1 Ti\u1EC1n VND"))

    If ans = 2 Then
        Exit Sub
    End If

    Application.UndoRecord.StartCustomRecord "RinWord Fix - Doc So VND"
    Selection.Collapse 0
    If ans = 6 Then
        Selection.TypeText " (" & Unesc("B\u1EB1ng ch\u1EEF: ") & readTxt & ")"
    Else
        Selection.TypeText readTxt
    End If
    Application.UndoRecord.EndCustomRecord
End Sub

Private Function HasDigits(ByVal s As String) As Boolean
    Dim i As Long
    Dim ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            HasDigits = True
            Exit Function
        End If
    Next i
    HasDigits = False
End Function

Public Function ReadVietnameseMoneyVND(ByVal rawInput As String) As String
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

    s = Replace(s, " ", "")
    s = Replace(s, "VND", "", 1, -1, vbTextCompare)
    s = Replace(s, "VN" & ChrW$(272), "", 1, -1, vbTextCompare)
    s = Replace(s, ChrW$(273), "")
    s = Replace(s, "d", "", 1, -1, vbTextCompare)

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
        res = ReadIntDigitsVN(cleanInt)
    End If
    If Len(cleanDec) > 0 Then
        res = res & " " & Unesc("ph\u1EA9y") & " " & ReadIntDigitsVN(cleanDec)
    End If
    If isNeg Then
        res = Unesc("\u00E2m") & " " & res
    End If

    res = Trim$(res)
    If Len(res) > 0 Then
        res = VnToUpper(Left$(res, 1)) & Mid$(res, 2) & " " & Unesc("\u0111\u1ED3ng ch\u1EB5n.")
        If Len(cleanDec) > 0 Then
            res = Replace(res, Unesc("\u0111\u1ED3ng ch\u1EB5n."), Unesc("\u0111\u1ED3ng."))
        End If
    End If
    ReadVietnameseMoneyVND = res
End Function

Private Function ReadIntDigitsVN(ByVal digits As String) As String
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
    Dim isFirstNonZero As Boolean

    units = Split(Unesc("|ngh\u00ECn|tri\u1EC7u|t\u1EF7|ngh\u00ECn t\u1EF7|tri\u1EC7u t\u1EF7"), "|")
    nLen = Len(digits)
    gCount = (nLen + 2) \ 3
    padded = String$(gCount * 3 - nLen, "0") & digits

    res = ""
    isFirstNonZero = True
    For gIdx = 1 To gCount
        grp = Mid$(padded, (gIdx - 1) * 3 + 1, 3)
        If grp <> "000" Then
            grpText = ReadThreeDigitsVN(grp, Not isFirstNonZero)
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
            isFirstNonZero = False
        End If
    Next gIdx
    ReadIntDigitsVN = Trim$(res)
End Function

Private Function ReadThreeDigitsVN(ByVal g As String, ByVal readZeroHundred As Boolean) As String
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
    ReadThreeDigitsVN = Trim$(res)
End Function

Public Sub WordText_InsertDateDongNai()
    InsertWordDateFormatted 1
End Sub

Public Sub WordText_InsertDateVN()
    InsertWordDateFormatted 2
End Sub

Public Sub WordText_InsertDateShort()
    InsertWordDateFormatted 3
End Sub

Private Sub InsertWordDateFormatted(ByVal fmtType As Long)
    Dim dStr As String
    Dim mStr As String
    Dim yStr As String
    Dim outTxt As String
    Dim dNow As Date

    If Documents.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi ch\u00E8n ng\u00E0y th\u00E1ng!"), 48, APP_NAME
        Exit Sub
    End If

    dNow = Date
    dStr = Format$(Day(dNow), "00")
    mStr = Format$(Month(dNow), "00")
    yStr = CStr(Year(dNow))

    Select Case fmtType
        Case 1
            outTxt = Unesc("\u0110\u1ED3ng Nai, ng\u00E0y ") & dStr & Unesc(" th\u00E1ng ") & mStr & Unesc(" n\u0103m ") & yStr
        Case 2
            outTxt = Unesc("ng\u00E0y ") & dStr & Unesc(" th\u00E1ng ") & mStr & Unesc(" n\u0103m ") & yStr
        Case Else
            outTxt = dStr & "/" & mStr & "/" & yStr
    End Select

    Application.UndoRecord.StartCustomRecord "RinWord Fix - Chen Ngay Thang"
    Selection.TypeText outTxt
    Application.UndoRecord.EndCustomRecord
End Sub
