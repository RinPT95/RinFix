Attribute VB_Name = "modRinExcelForms"
Option Explicit

' ==============================================================================
' RINEXCEL FIX v2.0.0 - FLOATING SPELLCHECK PANEL & PAGE NUMBER DIALOG CONTROLLER
' [LOCKED & VERIFIED] - Tang 3: UI Integration (Modeless UserForm + Arrow Nav)
' 100% Pure 7-bit ASCII Source - Full UTF-16 Unicode UI Captions at Runtime
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Private Const SUB_APP_NAME As String = "RinExcel Fix"

Private mSpellFrm As Object
Private mPageFrm As Object
Private mIssues() As RinSpellIssue
Private mIssueCount As Long
Private mCurIdx As Long

' ==============================================================================
' 1. BANG NHO NOI KIEM TRA CHINH TA & NGU PHAP TIENG VIET TRONG EXCEL
' ==============================================================================

Public Sub Excel_ShowSpellCheckerForm()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub

    Excel_ScanSheetIssues ws
    If mIssueCount = 0 Then
        Rin_MsgBox Uni("Tuy\u1EC7t v\u1EDDi! Kh\u00F4ng ph\u00E1t hi\u1EC7n l\u1ED7i ch\u00EDnh t\u1EA3 hay ng\u1EEF ph\u00E1p Ti\u1EBFng Vi\u1EC7t n\u00E0o tr\u00EAn trang t\u00EDnh!"), _
                   vbInformation, SUB_APP_NAME
        Exit Sub
    End If

    On Error Resume Next
    If mSpellFrm Is Nothing Then
        Set mSpellFrm = VBA.UserForms.Add("frmRinSpell")
    End If
    On Error GoTo 0

    If mSpellFrm Is Nothing Then
        Excel_FallbackInteractiveSpellLoop ws
        Exit Sub
    End If

    mCurIdx = 1
    mSpellFrm.Show 0 ' 0 = vbModeless (cho phep vua bam mui ten vua sua truc tiep tren o Excel)
    Excel_RefreshSpellFormUI True
End Sub

Public Sub FormSpell_OnInit(ByVal frm As Object)
    On Error Resume Next
    Set mSpellFrm = frm
    frm.Controls("lblTitle").Caption = Uni("KI\u1EC2M TRA CH\u00CDNH T\u1EA2 & NG\u1EEF PH\u00C1P TI\u1EBENG VI\u1EC6T")
    frm.Controls("lblBadCap").Caption = Uni("T\u1EEB / C\u1EE5m nghi l\u1ED7i:")
    frm.Controls("lblFixCap").Caption = Uni("S\u1EEDa th\u1EE7 c\u00F4ng th\u00E0nh:")
    frm.Controls("btnPrev").Caption = Uni("\u25C0 T\u1EEB tr\u01B0\u1EDBc")
    frm.Controls("btnNext").Caption = Uni("T\u1EEB ti\u1EBFp \u25B6")
    frm.Controls("btnApplyFix").Caption = Uni("S\u1EEDa T\u1EEB N\u00E0y")
    frm.Controls("btnIgnore").Caption = Uni("B\u1ECF Qua")
    frm.Controls("btnRescan").Caption = Uni("Qu\u00E9t L\u1EA1i")
    frm.Controls("btnClose").Caption = Uni("\u0110\u00F3ng")
    frm.Controls("lblCopyright").Caption = Rin_CopyrightText()
    On Error GoTo 0
End Sub

Public Sub FormSpell_Move(ByVal delta As Long)
    If mIssueCount <= 0 Then Exit Sub
    mCurIdx = mCurIdx + delta
    If mCurIdx < 1 Then mCurIdx = mIssueCount
    If mCurIdx > mIssueCount Then mCurIdx = 1
    Excel_RefreshSpellFormUI True
End Sub

Public Sub FormSpell_ApplyManualFix()
    Dim cell As Range
    Dim curTxt As String, newWord As String, updatedTxt As String
    Dim pos As Long

    If mIssueCount <= 0 Or mCurIdx < 1 Or mCurIdx > mIssueCount Then Exit Sub
    If mSpellFrm Is Nothing Then Exit Sub

    Set cell = Excel_ResolveTargetCell(mIssues(mCurIdx).TargetKey)
    If cell Is Nothing Then Exit Sub
    If cell.Worksheet.ProtectContents Then
        Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a (Protect Sheet), kh\u00F4ng th\u1EC3 ghi \u0111\u00E8 \u00F4!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If
    If cell.HasFormula Then
        Rin_MsgBox Uni("\u00D4 n\u00E0y ch\u1EE9a c\u00F4ng th\u1EE9c Excel, vui l\u00F2ng s\u1EEDa tr\u1EF1c ti\u1EBFp tr\u00EAn thanh Formula Bar!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    newWord = mSpellFrm.Controls("txtReplace").Text
    curTxt = GetCellTextSafe(cell)

    ' Tim tu loi gan vi tri CharOffset nhat
    pos = 0
    If mIssues(mCurIdx).CharOffset >= 1 And mIssues(mCurIdx).CharOffset <= Len(curTxt) Then
        pos = InStr(mIssues(mCurIdx).CharOffset, curTxt, mIssues(mCurIdx).BadText, vbBinaryCompare)
    End If
    If pos = 0 Then
        pos = InStr(1, curTxt, mIssues(mCurIdx).BadText, vbBinaryCompare)
    End If

    If pos = 0 Then
        mSpellFrm.Controls("lblReason").Caption = Uni("Kh\u00F4ng t\u00ECm th\u1EA5y t\u1EEB g\u1ED1c trong \u00F4 (c\u00F3 th\u1EC3 b\u1EA1n \u0111\u00E3 s\u1EEDa tr\u1EF1c ti\u1EBFp). B\u1EA5m 'T\u1EEB ti\u1EBFp' ho\u1EB7c 'Qu\u00E9t L\u1EA1i'!")
        Exit Sub
    End If

    updatedTxt = Left$(curTxt, pos - 1) & newWord & Mid$(curTxt, pos + Len(mIssues(mCurIdx).BadText))
    SafeSetCellText cell, updatedTxt

    RemoveIssueAtIndex mCurIdx
    If mIssueCount <= 0 Then
        mSpellFrm.Hide
        Rin_MsgBox Uni("\u0110\u00E3 x\u1EED l\u00FD xong to\u00E0n b\u1ED9 c\u00E1c t\u1EEB nghi l\u1ED7i ch\u00EDnh t\u1EA3 tr\u00EAn trang t\u00EDnh!"), vbInformation, SUB_APP_NAME
    Else
        If mCurIdx > mIssueCount Then mCurIdx = 1
        Excel_RefreshSpellFormUI True
    End If
End Sub

Public Sub FormSpell_IgnoreCurrent()
    If mIssueCount <= 0 Or mCurIdx < 1 Or mCurIdx > mIssueCount Then Exit Sub
    RinSpell_IgnoreWord mIssues(mCurIdx).BadText
    RemoveIssueAtIndex mCurIdx
    If mIssueCount <= 0 Then
        If Not mSpellFrm Is Nothing Then mSpellFrm.Hide
        Rin_MsgBox Uni("\u0110\u00E3 duy\u1EC7t xong danh s\u00E1ch ki\u1EC3m tra ch\u00EDnh t\u1EA3!"), vbInformation, SUB_APP_NAME
    Else
        If mCurIdx > mIssueCount Then mCurIdx = 1
        Excel_RefreshSpellFormUI True
    End If
End Sub

Public Sub FormSpell_Rescan()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub
    Excel_ScanSheetIssues ws
    If mIssueCount <= 0 Then
        If Not mSpellFrm Is Nothing Then mSpellFrm.Hide
        Rin_MsgBox Uni("Kh\u00F4ng c\u00F2n ph\u00E1t hi\u1EC7n l\u1ED7i ch\u00EDnh t\u1EA3 n\u00E0o!"), vbInformation, SUB_APP_NAME
    Else
        mCurIdx = 1
        Excel_RefreshSpellFormUI True
    End If
End Sub

Private Sub Excel_ScanSheetIssues(ByVal ws As Worksheet)
    Dim rng As Range
    Dim vals As Variant
    Dim rStart As Long, cStart As Long, nRows As Long, nCols As Long
    Dim lr As Long, lc As Long
    Dim txt As String, addr As String, v As Variant

    mIssueCount = 0
    Erase mIssues

    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    rStart = rng.Row
    cStart = rng.Column
    nRows = rng.Rows.Count
    nCols = rng.Columns.Count
    vals = rng.Value2

    For lr = 1 To nRows
        For lc = 1 To nCols
            If nRows = 1 And nCols = 1 Then
                v = vals
            Else
                v = vals(lr, lc)
            End If
            If Not IsEmpty(v) And Not IsError(v) Then
                If VarType(v) = vbString Then
                    txt = CStr(v)
                    If Len(txt) >= 2 Then
                        addr = ws.Cells(rStart + lr - 1, cStart + lc - 1).Address(False, False)
                        RinSpell_ScanTextBlock txt, Uni("\u00D4 ") & addr, ws.Name & "!" & addr, mIssues, mIssueCount, 300
                        If mIssueCount >= 300 Then Exit Sub
                    End If
                End If
            End If
        Next lc
    Next lr
End Sub

Private Sub Excel_RefreshSpellFormUI(ByVal doSelectCell As Boolean)
    Dim cell As Range

    If mSpellFrm Is Nothing Or mIssueCount <= 0 Then Exit Sub
    If mCurIdx < 1 Then mCurIdx = 1
    If mCurIdx > mIssueCount Then mCurIdx = mIssueCount

    On Error Resume Next
    If doSelectCell Then
        Set cell = Excel_ResolveTargetCell(mIssues(mCurIdx).TargetKey)
        If Not cell Is Nothing Then
            cell.Worksheet.Activate
            Application.Goto cell, False
            cell.Select
        End If
    End If

    mSpellFrm.Controls("lblStatus").Caption = Uni("L\u1ED7i ") & CStr(mCurIdx) & " / " & CStr(mIssueCount) & "  (" & mIssues(mCurIdx).LocationLabel & ")"
    mSpellFrm.Controls("txtBadWord").Text = mIssues(mCurIdx).BadText
    mSpellFrm.Controls("lblReason").Caption = mIssues(mCurIdx).Reason
    If Len(mIssues(mCurIdx).Suggestion) > 0 Then
        mSpellFrm.Controls("txtReplace").Text = mIssues(mCurIdx).Suggestion
    Else
        mSpellFrm.Controls("txtReplace").Text = mIssues(mCurIdx).BadText
    End If
    On Error GoTo 0
End Sub

Private Function Excel_ResolveTargetCell(ByVal tKey As String) As Range
    Dim bangPos As Long
    Dim sName As String, cAddr As String
    Dim ws As Worksheet

    On Error Resume Next
    bangPos = InStrRev(tKey, "!")
    If bangPos > 1 Then
        sName = Left$(tKey, bangPos - 1)
        cAddr = Mid$(tKey, bangPos + 1)
        Set ws = ActiveWorkbook.Worksheets(sName)
        If Not ws Is Nothing Then Set Excel_ResolveTargetCell = ws.Range(cAddr)
    End If
    On Error GoTo 0
End Function

Private Sub RemoveIssueAtIndex(ByVal idx As Long)
    Dim i As Long
    If idx < 1 Or idx > mIssueCount Then Exit Sub
    For i = idx To mIssueCount - 1
        mIssues(i) = mIssues(i + 1)
    Next i
    mIssueCount = mIssueCount - 1
End Sub

Private Sub Excel_FallbackInteractiveSpellLoop(ByVal ws As Worksheet)
    Dim i As Long, cell As Range, rep As String, curTxt As String, p As Long
    For i = 1 To mIssueCount
        Set cell = Excel_ResolveTargetCell(mIssues(i).TargetKey)
        If Not cell Is Nothing Then cell.Select
        rep = InputBox(Uni("L\u1ED7i ") & i & "/" & mIssueCount & " (" & mIssues(i).LocationLabel & "): [" & mIssues(i).BadText & "]" & vbCrLf & _
                       mIssues(i).Reason & vbCrLf & Uni("Nh\u1EADp t\u1EEB s\u1EEDa (B\u1EA5m Cancel \u0111\u1EC3 d\u1EEBng):"), _
                       Rin_AppTitle(SUB_APP_NAME), _
                       IIf(Len(mIssues(i).Suggestion) > 0, mIssues(i).Suggestion, mIssues(i).BadText))
        If Len(rep) = 0 Then Exit For
        If rep <> mIssues(i).BadText And Not cell Is Nothing Then
            If Not cell.HasFormula Then
                curTxt = GetCellTextSafe(cell)
                p = InStr(1, curTxt, mIssues(i).BadText, vbBinaryCompare)
                If p > 0 Then
                    SafeSetCellText cell, Left$(curTxt, p - 1) & rep & Mid$(curTxt, p + Len(mIssues(i).BadText))
                End If
            End If
        End If
    Next i
End Sub

' ==============================================================================
' 2. HOP THOAI TUY CHINH DANH DAU TRANG CHUYEN SAU (EXCEL)
' ==============================================================================

Public Sub Excel_ShowPageNumberForm()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub

    On Error Resume Next
    If mPageFrm Is Nothing Then
        Set mPageFrm = VBA.UserForms.Add("frmRinPageNum")
    End If
    On Error GoTo 0

    If mPageFrm Is Nothing Then
        Rin_MsgBox Uni("Kh\u00F4ng t\u00ECm th\u1EA5y h\u1ED9p tho\u1EA1i frmRinPageNum. Vui l\u00F2ng ch\u1EA1y l\u1EA1i CAI_DAT_RINFIX_1CLICK.bat!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    mPageFrm.Show 1 ' 1 = vbModal
End Sub

Public Sub FormPageNum_OnInit(ByVal frm As Object)
    On Error Resume Next
    Set mPageFrm = frm
    frm.Controls("lblTitle").Caption = Uni("TU\u1EF2 CH\u1EC8NH \u0110\u00C1NH D\u1EA4U S\u1ED0 TRANG CHUY\u00CAN S\u00C2U")
    frm.Controls("lblVPos").Caption = Uni("1. V\u1ECB tr\u00ED d\u1ECDc (Tr\u00EAn / D\u01B0\u1EDBi trang):")
    frm.Controls("optTop").Caption = Uni("Tr\u00EAn trang (Header)")
    frm.Controls("optBottom").Caption = Uni("D\u01B0\u1EDBi trang (Footer)")
    frm.Controls("optBottom").Value = True

    frm.Controls("lblHPos").Caption = Uni("2. V\u1ECB tr\u00ED ngang (Tr\u00E1i / Gi\u1EEFa / Ph\u1EA3i):")
    frm.Controls("optLeft").Caption = Uni("Tr\u00E1i")
    frm.Controls("optCenter").Caption = Uni("Gi\u1EEFa")
    frm.Controls("optRight").Caption = Uni("Ph\u1EA3i")
    frm.Controls("optCenter").Value = True

    frm.Controls("lblFmt").Caption = Uni("3. M\u1EABu hi\u1EC3n th\u1ECB:")
    With frm.Controls("cmbFormat")
        .Clear
        .AddItem "1, 2, 3..."
        .AddItem "Trang 1, Trang 2..."
        .AddItem "Trang 1/10, Trang 2/10..."
        .AddItem "- 1 -, - 2 -..."
        .ListIndex = 0
    End With

    frm.Controls("lblStartPhys").Caption = Uni("4. B\u1EAFt \u0111\u1EA7u \u0111\u00E1nh d\u1EA5u t\u1EEB trang th\u1EE9:")
    frm.Controls("txtStartPhys").Text = "1"
    frm.Controls("lblStartNum").Caption = Uni("S\u1ED1 \u0111\u1EBFm b\u1EAFt \u0111\u1EA7u (0 = theo trang th\u1EF1c):")
    frm.Controls("txtStartNum").Text = "0"

    frm.Controls("lblFilter").Caption = Uni("5. Tu\u1EF3 ch\u1ECDn c\u00E1 nh\u00E2n Hi\u1EC7n / \u1EA8n trang:")
    frm.Controls("optFilterNone").Caption = Uni("Hi\u1EC7n m\u1ECDi trang (t\u1EEB trang b\u1EAFt \u0111\u1EA7u)")
    frm.Controls("optFilterHide").Caption = Uni("KH\u00D4NG hi\u1EC7n \u1EDF c\u00E1c trang nh\u1EADp d\u01B0\u1EDBi")
    frm.Controls("optFilterOnly").Caption = Uni("CH\u1EC8 hi\u1EC7n \u1EDF c\u00E1c trang nh\u1EADp d\u01B0\u1EDBi")
    frm.Controls("optFilterNone").Value = True
    frm.Controls("lblPageList").Caption = Uni("Danh s\u00E1ch trang (VD: 1, 2, 5, 8-10):")
    frm.Controls("txtPageList").Text = ""

    frm.Controls("chkClearOld").Caption = Uni("Xo\u00E1 s\u1ED1 trang c\u0169 \u1EDF v\u1ECB tr\u00ED kh\u00E1c")
    frm.Controls("chkClearOld").Value = True

    frm.Controls("btnApply").Caption = Uni("\u00C1p D\u1EE5ng Ngay")
    frm.Controls("btnClearAll").Caption = Uni("Xo\u00E1 S\u1ED1 Trang")
    frm.Controls("btnClose").Caption = Uni("\u0110\u00F3ng")
    frm.Controls("lblCopyright").Caption = Rin_CopyrightText()
    On Error GoTo 0
End Sub

Public Sub FormPageNum_Apply()
    Dim vPos As Long, hPos As Long, fmtStyle As Long
    Dim startPhys As Long, startNum As Long, filterMode As Long
    Dim pageExpr As String, clearOld As Boolean

    If mPageFrm Is Nothing Then Exit Sub
    vPos = IIf(mPageFrm.Controls("optTop").Value, 0, 1)
    If mPageFrm.Controls("optLeft").Value Then
        hPos = 0
    ElseIf mPageFrm.Controls("optRight").Value Then
        hPos = 2
    Else
        hPos = 1
    End If

    fmtStyle = mPageFrm.Controls("cmbFormat").ListIndex
    If fmtStyle < 0 Then fmtStyle = 0

    startPhys = CLng(Val(mPageFrm.Controls("txtStartPhys").Text))
    If startPhys < 1 Then startPhys = 1
    startNum = CLng(Val(mPageFrm.Controls("txtStartNum").Text))
    If startNum < 0 Then startNum = 0

    If mPageFrm.Controls("optFilterHide").Value Then
        filterMode = 1
    ElseIf mPageFrm.Controls("optFilterOnly").Value Then
        filterMode = 2
    Else
        filterMode = 0
    End If

    pageExpr = Trim$(mPageFrm.Controls("txtPageList").Text)
    clearOld = CBool(mPageFrm.Controls("chkClearOld").Value)

    mPageFrm.Hide
    Excel_ApplyCustomPageNumbers vPos, hPos, fmtStyle, startPhys, startNum, filterMode, pageExpr, clearOld
End Sub

Public Sub FormPageNum_ClearAll()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub
    If Not mPageFrm Is Nothing Then mPageFrm.Hide
    ClearAllExcelPageNumbers ws
    Rin_MsgBox Uni("\u0110\u00E3 xo\u00E1 s\u1EA1ch \u0111\u00E1nh d\u1EA5u s\u1ED1 trang tr\u00EAn trang t\u00EDnh!"), vbInformation, SUB_APP_NAME
End Sub
