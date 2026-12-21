Attribute VB_Name = "modExcelTextTools"
Option Explicit

' ==============================================================================
' RinExcel Fix v3.1.1 - Tien Ich Van Ban Tieng Viet (100% Multi-Line Safe VBA)
' ==============================================================================

Private Const XL_CASE_UPPER As Long = 1
Private Const XL_CASE_LOWER As Long = 2
Private Const XL_CASE_SENTENCE As Long = 3
Private Const XL_CASE_TITLE As Long = 4

Public Sub Ribbon_SplitName2(control As IRibbonControl)
    ExcelText_SplitName2Cols
End Sub

Public Sub Ribbon_SplitName3(control As IRibbonControl)
    ExcelText_SplitName3Cols
End Sub

Public Sub Ribbon_MergeName(control As IRibbonControl)
    ExcelText_MergeNameCols
End Sub

Public Sub Ribbon_DelBlankRows(control As IRibbonControl)
    ExcelText_DeleteBlankRows
End Sub

Public Sub Ribbon_ZebraBlue(control As IRibbonControl)
    ExcelText_ZebraBlue
End Sub

Public Sub Ribbon_ZebraGray(control As IRibbonControl)
    ExcelText_ZebraGray
End Sub

Public Sub Ribbon_ZebraClear(control As IRibbonControl)
    ExcelText_ZebraClear
End Sub

Public Sub Ribbon_ExTcvn3Uni(control As IRibbonControl)
    ExcelText_Tcvn3ToUnicode
End Sub

Public Sub Ribbon_ExVniUni(control As IRibbonControl)
    ExcelText_VniToUnicode
End Sub

Public Sub Ribbon_ExUniTcvn3(control As IRibbonControl)
    ExcelText_UnicodeToTcvn3
End Sub

Public Sub Ribbon_ExUniVni(control As IRibbonControl)
    ExcelText_UnicodeToVni
End Sub

Public Sub Ribbon_ExCaseUpper(control As IRibbonControl)
    ExcelText_CaseUpper
End Sub

Public Sub Ribbon_ExCaseLower(control As IRibbonControl)
    ExcelText_CaseLower
End Sub

Public Sub Ribbon_ExCaseSentence(control As IRibbonControl)
    ExcelText_CaseSentence
End Sub

Public Sub Ribbon_ExCaseTitle(control As IRibbonControl)
    ExcelText_CaseTitle
End Sub

Public Sub Ribbon_SortVnAsc(control As IRibbonControl)
    ExcelText_SortVnAsc
End Sub

Public Sub Ribbon_SortVnDesc(control As IRibbonControl)
    ExcelText_SortVnDesc
End Sub

Public Sub Ribbon_SortVnLastName(control As IRibbonControl)
    ExcelText_SortVnByLastName
End Sub

Private Function ExGetVnLowerTable() As String
    Dim s As String
    s = Unesc("\u00E0\u00E1\u1EA3\u00E3\u1EA1\u0103\u1EB1\u1EAF\u1EB3\u1EB5\u1EB7\u00E2\u1EA7\u1EA5\u1EA9\u1EAB\u1EAD\u00E8")
    s = s & Unesc("\u00E9\u1EBB\u1EBD\u1EB9\u00EA\u1EC1\u1EBF\u1EC3\u1EC5\u1EC7\u00EC\u00ED\u1EC9\u0129\u1ECB\u00F2\u00F3\u1ECF")
    s = s & Unesc("\u00F5\u1ECD\u00F4\u1ED3\u1ED1\u1ED5\u1ED7\u1ED9\u01A1\u1EDD\u1EDB\u1EDF\u1EE1\u1EE3\u00F9\u00FA\u1EE7\u0169")
    s = s & Unesc("\u1EE5\u01B0\u1EEB\u1EE9\u1EED\u1EEF\u1EF1\u1EF3\u00FD\u1EF7\u1EF9\u1EF5\u0111")
    ExGetVnLowerTable = s
End Function

Private Function ExGetVnUpperTable() As String
    Dim s As String
    s = Unesc("\u00C0\u00C1\u1EA2\u00C3\u1EA0\u0102\u1EB0\u1EAE\u1EB2\u1EB4\u1EB6\u00C2\u1EA6\u1EA4\u1EA8\u1EAA\u1EAC\u00C8")
    s = s & Unesc("\u00C9\u1EBA\u1EBC\u1EB8\u00CA\u1EC0\u1EBE\u1EC2\u1EC4\u1EC6\u00CC\u00CD\u1EC8\u0128\u1ECA\u00D2\u00D3\u1ECE")
    s = s & Unesc("\u00D5\u1ECC\u00D4\u1ED2\u1ED0\u1ED4\u1ED6\u1ED8\u01A0\u1EDC\u1EDA\u1EDE\u1EE0\u1EE2\u00D9\u00DA\u1EE6\u0168")
    s = s & Unesc("\u1EE4\u01AF\u1EEA\u1EE8\u1EEC\u1EEE\u1EF0\u1EF2\u00DD\u1EF6\u1EF8\u1EF4\u0110")
    ExGetVnUpperTable = s
End Function

Private Function ExGetTcvn3LowerTable() As String
    Dim s As String
    s = Unesc("\u00B5\u00B8\u00B6\u00B7\u00B9\u00A8\u00BB\u00BE\u00BC\u00BD\u00C6\u00A9\u00C7\u00CA\u00C8\u00C9\u00CB\u00CC")
    s = s & Unesc("\u00D0\u00CE\u00CF\u00D1\u00AA\u00D2\u00D5\u00D3\u00D4\u00D6\u00D7\u00DD\u00D8\u00DC\u00DE\u00DF\u00E3\u00E1")
    s = s & Unesc("\u00E2\u00E4\u00AB\u00E5\u00E8\u00E6\u00E7\u00E9\u00AC\u00EA\u00ED\u00EB\u00EC\u00EE\u00EF\u00F3\u00F1\u00F2")
    s = s & Unesc("\u00F4\u00AD\u00F5\u00F8\u00F6\u00F7\u00F9\u00FA\u00FD\u00FB\u00FC\u00FE\u00AE")
    ExGetTcvn3LowerTable = s
End Function

Private Function ExGetVniUniPipeTable() As String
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
    ExGetVniUniPipeTable = s
End Function

Private Function ExGetVniEncPipeTable() As String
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
    ExGetVniEncPipeTable = s
End Function

Private Function ExGetSortAlphaTable() As String
    Dim s As String
    s = Unesc("0123456789a\u00E0\u00E1\u1EA3\u00E3\u1EA1\u0103\u1EB1\u1EAF\u1EB3")
    s = s & Unesc("\u1EB5\u1EB7\u00E2\u1EA7\u1EA5\u1EA9\u1EAB\u1EADbcd\u0111e\u00E8\u00E9\u1EBB\u1EBD\u1EB9\u00EA\u1EC1")
    s = s & Unesc("\u1EBF\u1EC3\u1EC5\u1EC7fghi\u00EC\u00ED\u1EC9\u0129\u1ECBjklmno\u00F2")
    s = s & Unesc("\u00F3\u1ECF\u00F5\u1ECD\u00F4\u1ED3\u1ED1\u1ED5\u1ED7\u1ED9\u01A1\u1EDD\u1EDB\u1EDF\u1EE1\u1EE3pqrs")
    s = s & Unesc("tu\u00F9\u00FA\u1EE7\u0169\u1EE5\u01B0\u1EEB\u1EE9\u1EED\u1EEF\u1EF1vwxy\u1EF3\u00FD\u1EF7")
    s = s & Unesc("\u1EF9\u1EF5z")
    ExGetSortAlphaTable = s
End Function

Private Function GetClippedSelectionSafe(ByVal ws As Worksheet) As Range
    Dim sel As Range
    Dim usedRng As Range
    Dim clipped As Range
    If Not TypeOf Selection Is Range Then
        Exit Function
    End If
    Set sel = Selection
    Set usedRng = ws.UsedRange
    If sel.Cells.CountLarge > 50000 Then
        Set clipped = Application.Intersect(sel, usedRng)
        If Not clipped Is Nothing Then
            Set GetClippedSelectionSafe = clipped
            Exit Function
        End If
    End If
    Set GetClippedSelectionSafe = sel
End Function

Public Sub ExcelText_SplitName2Cols()
    SplitFullNameCore False
End Sub

Public Sub ExcelText_SplitName3Cols()
    SplitFullNameCore True
End Sub

Private Sub SplitFullNameCore(ByVal threeCols As Boolean)
    Dim ws As Worksheet
    Dim rng As Range
    Dim c As Range
    Dim fullName As String
    Dim parts() As String
    Dim nParts As Long
    Dim i As Long
    Dim ho As String
    Dim dem As String
    Dim ten As String
    Dim doneCnt As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet)!"), 48, APP_NAME
        Exit Sub
    End If

    Set rng = GetClippedSelectionSafe(ws)
    If rng Is Nothing Then
        Exit Sub
    End If
    If rng.Columns.Count > 1 Then
        MsgBoxUni Unesc("Vui l\u00F2ng ch\u1EC9 b\u00F4i \u0111en 1 c\u1ED9t ch\u1EE9a H\u1ECD v\u00E0 T\u00EAn c\u1EA7n t\u00E1ch!"), 48, APP_NAME
        Exit Sub
    End If

    On Error GoTo ErrSplit
    Application.ScreenUpdating = False
    doneCnt = 0

    For Each c In rng.Cells
        If Not IsError(c.Value) And Not IsEmpty(c.Value) Then
            fullName = CollapseSpacesVN(CStr(c.Value))
            If Len(fullName) > 0 Then
                parts = Split(fullName, " ")
                nParts = UBound(parts) - LBound(parts) + 1
                If threeCols Then
                    If nParts = 1 Then
                        ho = ""
                        dem = ""
                        ten = parts(0)
                    ElseIf nParts = 2 Then
                        ho = parts(0)
                        dem = ""
                        ten = parts(1)
                    Else
                        ho = parts(0)
                        ten = parts(UBound(parts))
                        dem = ""
                        For i = 1 To UBound(parts) - 1
                            If Len(dem) > 0 Then
                                dem = dem & " "
                            End If
                            dem = dem & parts(i)
                        Next i
                    End If
                    c.Offset(0, 1).Value = ho
                    c.Offset(0, 2).Value = dem
                    c.Offset(0, 3).Value = ten
                Else
                    If nParts = 1 Then
                        ho = ""
                        ten = parts(0)
                    Else
                        ten = parts(UBound(parts))
                        ho = ""
                        For i = 0 To UBound(parts) - 1
                            If Len(ho) > 0 Then
                                ho = ho & " "
                            End If
                            ho = ho & parts(i)
                        Next i
                    End If
                    c.Offset(0, 1).Value = ho
                    c.Offset(0, 2).Value = ten
                End If
                doneCnt = doneCnt + 1
            End If
        End If
    Next c

    Application.ScreenUpdating = True
    MsgBoxUni Unesc("\u0110\u00E3 t\u00E1ch xong H\u1ECD v\u00E0 T\u00EAn cho ") & doneCnt & Unesc(" d\u00F2ng sang c\u00E1c c\u1ED9t b\u00EAn ph\u1EA3i!"), 64, APP_NAME
    Exit Sub

ErrSplit:
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi t\u00E1ch H\u1ECD v\u00E0 T\u00EAn: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelText_MergeNameCols()
    Dim ws As Worksheet
    Dim rng As Range
    Dim r As Long
    Dim cIdx As Long
    Dim merged As String
    Dim partTxt As String
    Dim doneCnt As Long
    Dim destCol As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet)!"), 48, APP_NAME
        Exit Sub
    End If

    Set rng = GetClippedSelectionSafe(ws)
    If rng Is Nothing Then
        Exit Sub
    End If
    If rng.Columns.Count < 2 Then
        MsgBoxUni Unesc("Vui l\u00F2ng b\u00F4i \u0111en t\u1EEB 2 c\u1ED9t tr\u1EDF l\u00EAn \u0111\u1EC3 gh\u00E9p sang c\u1ED9t k\u1EBF b\u00EAn ph\u1EA3i!"), 48, APP_NAME
        Exit Sub
    End If

    On Error GoTo ErrMerge
    Application.ScreenUpdating = False
    destCol = rng.Column + rng.Columns.Count
    doneCnt = 0

    For r = rng.Row To rng.Row + rng.Rows.Count - 1
        merged = ""
        For cIdx = rng.Column To rng.Column + rng.Columns.Count - 1
            If Not IsError(ws.Cells(r, cIdx).Value) And Not IsEmpty(ws.Cells(r, cIdx).Value) Then
                partTxt = CollapseSpacesVN(CStr(ws.Cells(r, cIdx).Value))
                If Len(partTxt) > 0 Then
                    If Len(merged) > 0 Then
                        merged = merged & " "
                    End If
                    merged = merged & partTxt
                End If
            End If
        Next cIdx
        If Len(merged) > 0 Then
            ws.Cells(r, destCol).Value = merged
            doneCnt = doneCnt + 1
        End If
    Next r

    Application.ScreenUpdating = True
    MsgBoxUni Unesc("\u0110\u00E3 gh\u00E9p xong H\u1ECD v\u00E0 T\u00EAn cho ") & doneCnt & Unesc(" d\u00F2ng v\u00E0o c\u1ED9t k\u1EBF b\u00EAn ph\u1EA3i!"), 64, APP_NAME
    Exit Sub

ErrMerge:
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi gh\u00E9p H\u1ECD v\u00E0 T\u00EAn: ") & Err.Description, 48, APP_NAME
End Sub

Private Function CollapseSpacesVN(ByVal s As String) As String
    Dim res As String
    res = Trim$(Replace(s, ChrW$(160), " "))
    Do While InStr(res, "  ") > 0
        res = Replace(res, "  ", " ")
    Loop
    CollapseSpacesVN = res
End Function

Public Sub ExcelText_DeleteBlankRows()
    Dim ws As Worksheet
    Dim rng As Range
    Dim r As Long
    Dim delCnt As Long
    Dim rowRng As Range

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet)!"), 48, APP_NAME
        Exit Sub
    End If

    Set rng = GetClippedSelectionSafe(ws)
    If rng Is Nothing Then
        Exit Sub
    End If
    If rng.Cells.CountLarge = 1 Then
        Set rng = ws.UsedRange
    End If

    If MsgBoxUni(Unesc("X\u00F3a to\u00E0n b\u1ED9 c\u00E1c h\u00E0ng tr\u1ED1ng trong v\u00F9ng ") & rng.Address(False, False) & "?", 36, APP_NAME) <> 6 Then
        Exit Sub
    End If

    On Error GoTo ErrDel
    Application.ScreenUpdating = False
    delCnt = 0
    For r = rng.Row + rng.Rows.Count - 1 To rng.Row Step -1
        Set rowRng = ws.Range(ws.Cells(r, rng.Column), ws.Cells(r, rng.Column + rng.Columns.Count - 1))
        If Application.WorksheetFunction.CountA(rowRng) = 0 Then
            ws.Rows(r).Delete
            delCnt = delCnt + 1
        End If
    Next r
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("\u0110\u00E3 x\u00F3a s\u1EA1ch ") & delCnt & Unesc(" h\u00E0ng tr\u1EAFng!"), 64, APP_NAME
    Exit Sub

ErrDel:
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi x\u00F3a h\u00E0ng tr\u1EAFng: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelText_ZebraBlue()
    ApplyZebraColor RGB(238, 246, 255)
End Sub

Public Sub ExcelText_ZebraGray()
    ApplyZebraColor RGB(243, 244, 246)
End Sub

Public Sub ExcelText_ZebraClear()
    ApplyZebraColor -1
End Sub

Private Sub ApplyZebraColor(ByVal fillColor As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim r As Long
    Dim idx As Long
    Dim rowSlice As Range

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

    Set rng = GetClippedSelectionSafe(ws)
    If rng Is Nothing Then
        Exit Sub
    End If
    If rng.Cells.CountLarge = 1 Then
        Set rng = ws.UsedRange
    End If

    On Error GoTo ErrZebra
    Application.ScreenUpdating = False
    idx = 0
    For r = rng.Row To rng.Row + rng.Rows.Count - 1
        Set rowSlice = ws.Range(ws.Cells(r, rng.Column), ws.Cells(r, rng.Column + rng.Columns.Count - 1))
        If fillColor < 0 Then
            rowSlice.Interior.ColorIndex = xlNone
        Else
            idx = idx + 1
            If (idx Mod 2) = 0 Then
                rowSlice.Interior.Color = fillColor
            Else
                rowSlice.Interior.ColorIndex = xlNone
            End If
        End If
    Next r
    Application.ScreenUpdating = True
    Exit Sub

ErrZebra:
    Application.ScreenUpdating = True
End Sub

Public Sub ExcelText_Tcvn3ToUnicode()
    ConvertExcelSelectionEncoding 1
End Sub

Public Sub ExcelText_VniToUnicode()
    ConvertExcelSelectionEncoding 2
End Sub

Public Sub ExcelText_UnicodeToTcvn3()
    ConvertExcelSelectionEncoding 3
End Sub

Public Sub ExcelText_UnicodeToVni()
    ConvertExcelSelectionEncoding 4
End Sub

Private Sub ConvertExcelSelectionEncoding(ByVal convMode As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim c As Range
    Dim targetFont As String
    Dim doneCnt As Long
    Dim skipFormula As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet)!"), 48, APP_NAME
        Exit Sub
    End If

    Set rng = GetClippedSelectionSafe(ws)
    If rng Is Nothing Then
        Exit Sub
    End If
    If rng.Cells.CountLarge = 1 Then
        Set rng = ws.UsedRange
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
    Application.ScreenUpdating = False
    doneCnt = 0
    skipFormula = 0

    For Each c In rng.Cells
        If c.HasFormula Then
            skipFormula = skipFormula + 1
        ElseIf Not IsError(c.Value) And Not IsEmpty(c.Value) And Not IsNumeric(c.Value) And Not IsDate(c.Value) Then
            Select Case convMode
                Case 1
                    c.Value = ExConvertTcvn3ToUnicode(CStr(c.Value))
                Case 2
                    c.Value = ExConvertVniToUnicode(CStr(c.Value))
                Case 3
                    c.Value = ExConvertUnicodeToTcvn3(CStr(c.Value))
                Case 4
                    c.Value = ExConvertUnicodeToVni(CStr(c.Value))
            End Select
            c.Font.Name = targetFont
            doneCnt = doneCnt + 1
        End If
    Next c

    Application.ScreenUpdating = True
    MsgBoxUni _
        Unesc("\u0110\u00E3 chuy\u1EC3n m\u00E3 v\u00E0 \u0111\u1ED5i ph\u00F4ng '") & targetFont & _
        Unesc("' cho ") & doneCnt & Unesc(" \u00F4 v\u0103n b\u1EA3n! (Gi\u1EEF nguy\u00EAn ") & skipFormula & Unesc(" \u00F4 c\u00F4ng th\u1EE9c)"), _
        64, Unesc("RinExcel Fix - Chuy\u1EC3n Font Ch\u1EEF")
    Exit Sub

ErrConv:
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi chuy\u1EC3n m\u00E3 font: ") & Err.Description, 48, APP_NAME
End Sub

Public Function ExConvertTcvn3ToUnicode(ByVal s As String) As String
    Dim tcLo As String
    Dim uniLo As String
    Dim tcUp As String
    Dim uniUp As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    tcLo = ExGetTcvn3LowerTable()
    uniLo = ExGetVnLowerTable()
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
    ExConvertTcvn3ToUnicode = res
End Function

Public Function ExConvertUnicodeToTcvn3(ByVal s As String) As String
    Dim tcLo As String
    Dim uniLo As String
    Dim uniUpAll As String
    Dim tcUp As String
    Dim uniUp7 As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    tcLo = ExGetTcvn3LowerTable()
    uniLo = ExGetVnLowerTable()
    uniUpAll = ExGetVnUpperTable()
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
    ExConvertUnicodeToTcvn3 = res
End Function

Public Function ExConvertVniToUnicode(ByVal s As String) As String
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
    arrU = Split(ExGetVniUniPipeTable(), "|")
    arrV = Split(ExGetVniEncPipeTable(), "|")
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
                GoTo NextExVni
            End If
        End If
        oneCh = Mid$(s, i, 1)
        If dict.Exists(oneCh) Then
            outParts(outCnt) = dict(oneCh)
        Else
            outParts(outCnt) = oneCh
        End If
        i = i + 1
NextExVni:
    Loop
    ReDim Preserve outParts(1 To outCnt)
    ExConvertVniToUnicode = Join(outParts, "")
End Function

Public Function ExConvertUnicodeToVni(ByVal s As String) As String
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
    arrU = Split(ExGetVniUniPipeTable(), "|")
    arrV = Split(ExGetVniEncPipeTable(), "|")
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
    ExConvertUnicodeToVni = Join(outParts, "")
End Function

Public Sub ExcelText_CaseUpper()
    ApplyExcelVnCase XL_CASE_UPPER
End Sub

Public Sub ExcelText_CaseLower()
    ApplyExcelVnCase XL_CASE_LOWER
End Sub

Public Sub ExcelText_CaseSentence()
    ApplyExcelVnCase XL_CASE_SENTENCE
End Sub

Public Sub ExcelText_CaseTitle()
    ApplyExcelVnCase XL_CASE_TITLE
End Sub

Private Sub ApplyExcelVnCase(ByVal mode As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim c As Range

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

    Set rng = GetClippedSelectionSafe(ws)
    If rng Is Nothing Then
        Exit Sub
    End If

    On Error GoTo ErrCase
    Application.ScreenUpdating = False
    For Each c In rng.Cells
        If Not c.HasFormula And Not IsError(c.Value) And Not IsEmpty(c.Value) Then
            If Not IsNumeric(c.Value) And Not IsDate(c.Value) Then
                c.Value = ExTransformVnCase(CStr(c.Value), mode)
            End If
        End If
    Next c
    Application.ScreenUpdating = True
    Exit Sub

ErrCase:
    Application.ScreenUpdating = True
End Sub

Public Function ExVnToUpper(ByVal s As String) As String
    Dim loStr As String
    Dim upStr As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    loStr = ExGetVnLowerTable()
    upStr = ExGetVnUpperTable()
    res = UCase$(s)
    For i = 1 To Len(res)
        ch = Mid$(res, i, 1)
        p = InStr(1, loStr, ch, vbBinaryCompare)
        If p > 0 Then
            Mid$(res, i, 1) = Mid$(upStr, p, 1)
        End If
    Next i
    ExVnToUpper = res
End Function

Public Function ExVnToLower(ByVal s As String) As String
    Dim loStr As String
    Dim upStr As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim res As String

    loStr = ExGetVnLowerTable()
    upStr = ExGetVnUpperTable()
    res = LCase$(s)
    For i = 1 To Len(res)
        ch = Mid$(res, i, 1)
        p = InStr(1, upStr, ch, vbBinaryCompare)
        If p > 0 Then
            Mid$(res, i, 1) = Mid$(loStr, p, 1)
        End If
    Next i
    ExVnToLower = res
End Function

Public Function ExTransformVnCase(ByVal s As String, ByVal mode As Long) As String
    Dim res As String
    Dim ch As String
    Dim i As Long
    Dim capNext As Boolean

    If Len(s) = 0 Then
        Exit Function
    End If

    Select Case mode
        Case XL_CASE_UPPER
            ExTransformVnCase = ExVnToUpper(s)
        Case XL_CASE_LOWER
            ExTransformVnCase = ExVnToLower(s)
        Case XL_CASE_SENTENCE
            res = ExVnToLower(s)
            capNext = True
            For i = 1 To Len(res)
                ch = Mid$(res, i, 1)
                If capNext And ExIsVnLetter(ch) Then
                    Mid$(res, i, 1) = ExVnToUpper(ch)
                    capNext = False
                ElseIf ch = "." Or ch = "!" Or ch = "?" Or ch = vbLf Then
                    capNext = True
                ElseIf ExIsVnLetter(ch) Or (ch >= "0" And ch <= "9") Then
                    capNext = False
                End If
            Next i
            ExTransformVnCase = res
        Case XL_CASE_TITLE
            res = ExVnToLower(s)
            capNext = True
            For i = 1 To Len(res)
                ch = Mid$(res, i, 1)
                If capNext And ExIsVnLetter(ch) Then
                    Mid$(res, i, 1) = ExVnToUpper(ch)
                    capNext = False
                ElseIf ch = " " Or ch = vbTab Or ch = "-" Or ch = "/" Or ch = "(" Or ch = "[" Or ch = vbLf Then
                    capNext = True
                Else
                    capNext = False
                End If
            Next i
            ExTransformVnCase = res
        Case Else
            ExTransformVnCase = s
    End Select
End Function

Private Function ExIsVnLetter(ByVal ch As String) As Boolean
    If (ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z") Then
        ExIsVnLetter = True
        Exit Function
    End If
    If InStr(1, ExGetVnLowerTable(), ch, vbBinaryCompare) > 0 Then
        ExIsVnLetter = True
    ElseIf InStr(1, ExGetVnUpperTable(), ch, vbBinaryCompare) > 0 Then
        ExIsVnLetter = True
    Else
        ExIsVnLetter = False
    End If
End Function

Public Sub ExcelText_SortVnAsc()
    SortVietnameseCore True, False
End Sub

Public Sub ExcelText_SortVnDesc()
    SortVietnameseCore False, False
End Sub

Public Sub ExcelText_SortVnByLastName()
    SortVietnameseCore True, True
End Sub

Private Sub SortVietnameseCore(ByVal ascending As Boolean, ByVal byLastName As Boolean)
    Dim ws As Worksheet
    Dim keyRng As Range
    Dim tblRng As Range
    Dim fullSortRng As Range
    Dim helperCol As Long
    Dim r As Long
    Dim keyCol As Long
    Dim rawTxt As String
    Dim sortOrder As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet)!"), 48, APP_NAME
        Exit Sub
    End If

    Set keyRng = GetClippedSelectionSafe(ws)
    If keyRng Is Nothing Then
        Exit Sub
    End If
    If keyRng.Rows.Count < 2 Then
        MsgBoxUni Unesc("Vui l\u00F2ng b\u00F4i \u0111en c\u1ED9t d\u1EEF li\u1EC7u (t\u1EEB 2 d\u00F2ng tr\u1EDF l\u00EAn) c\u1EA7n s\u1EAFp x\u1EBFp!"), 48, APP_NAME
        Exit Sub
    End If

    keyCol = keyRng.Column
    If keyRng.Columns.Count = 1 Then
        Set tblRng = ws.Range( _
            ws.Cells(keyRng.Row, ws.UsedRange.Column), _
            ws.Cells(keyRng.Row + keyRng.Rows.Count - 1, ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1))
    Else
        Set tblRng = keyRng
    End If

    On Error GoTo ErrSort
    Application.ScreenUpdating = False
    helperCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count + 2
    For r = tblRng.Row To tblRng.Row + tblRng.Rows.Count - 1
        If IsError(ws.Cells(r, keyCol).Value) Or IsEmpty(ws.Cells(r, keyCol).Value) Then
            rawTxt = ""
        Else
            rawTxt = CollapseSpacesVN(CStr(ws.Cells(r, keyCol).Value))
        End If
        ws.Cells(r, helperCol).Value = "'" & BuildVnSortKey(rawTxt, byLastName)
    Next r

    Set fullSortRng = ws.Range( _
        ws.Cells(tblRng.Row, tblRng.Column), _
        ws.Cells(tblRng.Row + tblRng.Rows.Count - 1, helperCol))

    If ascending Then
        sortOrder = 1
    Else
        sortOrder = 2
    End If

    ws.Sort.SortFields.Clear
    ws.Sort.SortFields.Add _
        Key:=ws.Range(ws.Cells(tblRng.Row, helperCol), ws.Cells(tblRng.Row + tblRng.Rows.Count - 1, helperCol)), _
        SortOn:=0, Order:=sortOrder, DataOption:=0
    With ws.Sort
        .SetRange fullSortRng
        .Header = 2
        .MatchCase = False
        .Orientation = 1
        .Apply
    End With

    ws.Columns(helperCol).ClearContents
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("\u0110\u00E3 s\u1EAFp x\u1EBFp xong chu\u1EA9n b\u1EA3ng ch\u1EEF c\u00E1i Ti\u1EBFng Vi\u1EC7t!"), 64, APP_NAME
    Exit Sub

ErrSort:
    On Error Resume Next
    If helperCol > 0 Then
        ws.Columns(helperCol).ClearContents
    End If
    Application.ScreenUpdating = True
    On Error GoTo 0
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi s\u1EAFp x\u1EBFp Ti\u1EBFng Vi\u1EC7t: ") & Err.Description, 48, APP_NAME
End Sub

Public Function BuildVnSortKey(ByVal txt As String, ByVal byLastName As Boolean) As String
    Dim target As String
    Dim parts() As String
    Dim i As Long
    Dim p As Long
    Dim ch As String
    Dim alpha As String
    Dim res As String

    If Len(txt) = 0 Then
        BuildVnSortKey = "999"
        Exit Function
    End If

    If byLastName Then
        parts = Split(txt, " ")
        If UBound(parts) >= 1 Then
            target = parts(UBound(parts)) & " " & txt
        Else
            target = txt
        End If
    Else
        target = txt
    End If

    target = ExVnToLower(target)
    alpha = ExGetSortAlphaTable()
    res = ""
    For i = 1 To Len(target)
        ch = Mid$(target, i, 1)
        If ch = " " Then
            res = res & "000"
        Else
            p = InStr(1, alpha, ch, vbBinaryCompare)
            If p > 0 Then
                res = res & Format$(p, "000")
            Else
                res = res & "500"
            End If
        End If
    Next i
    BuildVnSortKey = res
End Function
