Attribute VB_Name = "modRinWordForms"
Option Explicit

' ==============================================================================
' RINWORD FIX v2.0.0 - FLOATING SPELLCHECK PANEL & PAGE NUMBER DIALOG CONTROLLER
' [LOCKED & VERIFIED] - Tang 3: UI Integration (Modeless UserForm + Arrow Nav)
' 100% Pure 7-bit ASCII Source - Full UTF-16 Unicode UI Captions at Runtime
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Private Const SUB_APP_NAME As String = "RinWord Fix"

Private mSpellFrm As Object
Private mPageFrm As Object
Private mIssues() As RinSpellIssue
Private mIssueCount As Long
Private mCurIdx As Long

' ==============================================================================
' 1. BANG NHO NOI KIEM TRA CHINH TA & NGU PHAP TIENG VIET (MODELESS + MUI TEN)
' ==============================================================================

Public Sub Word_ShowSpellCheckerForm()
    Dim doc As Document
    If Not ValidateActiveDoc(doc) Then Exit Sub

    Word_ScanDocumentIssues doc
    If mIssueCount = 0 Then
        Rin_MsgBox Uni("Tuy\u1EC7t v\u1EDDi! Kh\u00F4ng ph\u00E1t hi\u1EC7n l\u1ED7i ch\u00EDnh t\u1EA3 hay ng\u1EEF ph\u00E1p Ti\u1EBFng Vi\u1EC7t n\u00E0o trong ph\u1EA1m vi ki\u1EC3m tra!"), _
                   vbInformation, SUB_APP_NAME
        Exit Sub
    End If

    On Error Resume Next
    If mSpellFrm Is Nothing Then
        Set mSpellFrm = VBA.UserForms.Add("frmRinSpell")
    End If
    On Error GoTo 0

    If mSpellFrm Is Nothing Then
        Word_FallbackInteractiveSpellLoop doc
        Exit Sub
    End If

    mCurIdx = 1
    mSpellFrm.Show 0 ' 0 = vbModeless (cho phep vua bam mui ten vua sua thu cong tren tai lieu)
    Word_RefreshSpellFormUI True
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
    Word_RefreshSpellFormUI True
End Sub

Public Sub FormSpell_ApplyManualFix()
    Dim doc As Document
    Dim newTxt As String
    Dim hitRng As Range

    If mIssueCount <= 0 Or mCurIdx < 1 Or mCurIdx > mIssueCount Then Exit Sub
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If mSpellFrm Is Nothing Then Exit Sub

    newTxt = mSpellFrm.Controls("txtReplace").Text
    Set hitRng = Word_LocateIssueRange(doc, mIssues(mCurIdx))
    If hitRng Is Nothing Then
        mSpellFrm.Controls("lblReason").Caption = Uni("Kh\u00F4ng t\u00ECm th\u1EA5y v\u1ECB tr\u00ED g\u1ED1c (c\u00F3 th\u1EC3 b\u1EA1n \u0111\u00E3 s\u1EEDa tr\u1EF1c ti\u1EBFp tr\u00EAn t\u00E0i li\u1EC7u). H\u00E3y b\u1EA5m 'T\u1EEB ti\u1EBFp' ho\u1EB7c 'Qu\u00E9t L\u1EA1i'!")
        Exit Sub
    End If

    On Error GoTo ErrFix
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Sua Chinh Ta"
    hitRng.Text = newTxt
    hitRng.Select
    Application.UndoRecord.EndCustomRecord

    RemoveIssueAtIndex mCurIdx
    If mIssueCount <= 0 Then
        mSpellFrm.Hide
        Rin_MsgBox Uni("\u0110\u00E3 x\u1EED l\u00FD xong to\u00E0n b\u1ED9 c\u00E1c t\u1EEB nghi l\u1ED7i ch\u00EDnh t\u1EA3!"), vbInformation, SUB_APP_NAME
    Else
        If mCurIdx > mIssueCount Then mCurIdx = 1
        Word_RefreshSpellFormUI True
    End If
    Exit Sub
ErrFix:
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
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
        Word_RefreshSpellFormUI True
    End If
End Sub

Public Sub FormSpell_Rescan()
    Dim doc As Document
    If Not ValidateActiveDoc(doc) Then Exit Sub
    Word_ScanDocumentIssues doc
    If mIssueCount <= 0 Then
        If Not mSpellFrm Is Nothing Then mSpellFrm.Hide
        Rin_MsgBox Uni("Kh\u00F4ng c\u00F2n ph\u00E1t hi\u1EC7n l\u1ED7i ch\u00EDnh t\u1EA3 n\u00E0o!"), vbInformation, SUB_APP_NAME
    Else
        mCurIdx = 1
        Word_RefreshSpellFormUI True
    End If
End Sub

Private Sub Word_ScanDocumentIssues(ByVal doc As Document)
    Dim scanRng As Range
    Dim p As Paragraph
    Dim pIdx As Long
    Dim rawTxt As String
    Dim approxStart As Long

    mIssueCount = 0
    Erase mIssues

    If Selection.Type <> wdSelectionIP And Selection.Range.End > Selection.Range.Start + 2 Then
        Set scanRng = Selection.Range.Duplicate
    Else
        Set scanRng = doc.Content
    End If

    pIdx = 0
    For Each p In scanRng.Paragraphs
        pIdx = pIdx + 1
        rawTxt = CleanParagraphForSpell(p.Range.Text)
        If Len(rawTxt) >= 2 Then
            approxStart = p.Range.Start
            RinSpell_ScanTextBlock rawTxt, Uni("\u0110o\u1EA1n ") & CStr(pIdx), CStr(approxStart), mIssues, mIssueCount, 300
            If mIssueCount >= 300 Then Exit For
        End If
    Next p
End Sub

Private Function CleanParagraphForSpell(ByVal s As String) As String
    s = Replace(s, Chr$(7), " ")
    s = Replace(s, Chr$(13), " ")
    s = Replace(s, Chr$(11), " ")
    s = Replace(s, Chr$(9), " ")
    s = Replace(s, Chr$(160), " ")
    CleanParagraphForSpell = s
End Function

Private Sub Word_RefreshSpellFormUI(ByVal doSelectInDoc As Boolean)
    Dim hitRng As Range
    Dim pageNo As Long

    If mSpellFrm Is Nothing Or mIssueCount <= 0 Then Exit Sub
    If mCurIdx < 1 Then mCurIdx = 1
    If mCurIdx > mIssueCount Then mCurIdx = mIssueCount

    On Error Resume Next
    If doSelectInDoc And Documents.Count > 0 Then
        Set hitRng = Word_LocateIssueRange(ActiveDocument, mIssues(mCurIdx))
        If Not hitRng Is Nothing Then
            hitRng.Select
            ActiveWindow.ScrollIntoView hitRng, True
            pageNo = hitRng.Information(wdActiveEndPageNumber)
        End If
    End If

    Dim locText As String
    locText = mIssues(mCurIdx).LocationLabel
    If pageNo > 0 Then locText = Uni("Trang ") & CStr(pageNo) & " - " & locText

    mSpellFrm.Controls("lblStatus").Caption = Uni("L\u1ED7i ") & CStr(mCurIdx) & " / " & CStr(mIssueCount) & "  (" & locText & ")"
    mSpellFrm.Controls("txtBadWord").Text = mIssues(mCurIdx).BadText
    mSpellFrm.Controls("lblReason").Caption = mIssues(mCurIdx).Reason
    If Len(mIssues(mCurIdx).Suggestion) > 0 Then
        mSpellFrm.Controls("txtReplace").Text = mIssues(mCurIdx).Suggestion
    Else
        mSpellFrm.Controls("txtReplace").Text = mIssues(mCurIdx).BadText
    End If
    On Error GoTo 0
End Sub

Private Function Word_LocateIssueRange(ByVal doc As Document, ByRef item As RinSpellIssue) As Range
    Dim baseStart As Long, approxPos As Long
    Dim wStart As Long, wEnd As Long
    Dim r As Range

    On Error Resume Next
    baseStart = CLng(Val(item.TargetKey))
    approxPos = baseStart + item.CharOffset - 1
    wStart = approxPos - 120
    If wStart < 0 Then wStart = 0
    wEnd = approxPos + Len(item.BadText) + 240
    If wEnd > doc.Content.End Then wEnd = doc.Content.End

    Set r = doc.Range(wStart, wEnd)
    With r.Find
        .ClearFormatting
        .Text = item.BadText
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = True
        .MatchWholeWord = False
        .MatchWildcards = False
        If .Execute Then
            Set Word_LocateIssueRange = r
            Exit Function
        End If
    End With

    ' Fallback tim toan tai lieu neu nguoi dung vua chen nhieu doan dai phia tren
    Set r = doc.Content.Duplicate
    With r.Find
        .ClearFormatting
        .Text = item.BadText
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = True
        If .Execute Then Set Word_LocateIssueRange = r
    End With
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

Private Sub Word_FallbackInteractiveSpellLoop(ByVal doc As Document)
    Dim i As Long, hitRng As Range, rep As String
    For i = 1 To mIssueCount
        Set hitRng = Word_LocateIssueRange(doc, mIssues(i))
        If Not hitRng Is Nothing Then hitRng.Select
        rep = InputBox(Uni("L\u1ED7i ") & i & "/" & mIssueCount & ": [" & mIssues(i).BadText & "]" & vbCrLf & _
                       mIssues(i).Reason & vbCrLf & Uni("Nh\u1EADp t\u1EEB s\u1EEDa (B\u1EA5m Cancel \u0111\u1EC3 d\u1EEBng):"), _
                       Rin_AppTitle(SUB_APP_NAME), _
                       IIf(Len(mIssues(i).Suggestion) > 0, mIssues(i).Suggestion, mIssues(i).BadText))
        If Len(rep) = 0 Then Exit For
        If rep <> mIssues(i).BadText And Not hitRng Is Nothing Then
            hitRng.Text = rep
        End If
    Next i
End Sub

' ==============================================================================
' 2. HOP THOAI TUY CHINH DANH DAU TRANG CHUYEN SAU (WORD)
' ==============================================================================

Public Sub Word_ShowPageNumberForm()
    Dim doc As Document
    If Not ValidateActiveDoc(doc) Then Exit Sub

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
    Word_ApplyCustomPageNumbers vPos, hPos, fmtStyle, startPhys, startNum, filterMode, pageExpr, clearOld
End Sub

Public Sub FormPageNum_ClearAll()
    Dim doc As Document, sec As Section, hfTypes As Variant, i As Long
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not mPageFrm Is Nothing Then mPageFrm.Hide

    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Xoa So Trang"
    hfTypes = Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)
    For Each sec In doc.Sections
        For i = LBound(hfTypes) To UBound(hfTypes)
            sec.Headers(hfTypes(i)).Range.Text = ""
            sec.Footers(hfTypes(i)).Range.Text = ""
        Next i
    Next sec
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
    Rin_MsgBox Uni("\u0110\u00E3 xo\u00E1 s\u1EA1ch \u0111\u00E1nh d\u1EA5u s\u1ED1 trang tr\u00EAn t\u00E0i li\u1EC7u!"), vbInformation, SUB_APP_NAME
End Sub
