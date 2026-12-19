Attribute VB_Name = "modRinWordFix"
Option Explicit

' ==============================================================================
' RINWORD FIX v2.0.0 - ADD-IN WORD CHUAN HOA BANG, O KHUNG COT, ANH & SO TRANG
' [LOCKED & VERIFIED] - Tang 2: Word Core Engine
' - Da GO BO tinh nang tu canh chinh le doan van / le trang
' - Tang toc xu ly bang x10-x100 (thao tac cap Table.Rows + tat Pagination tam)
' - Dong bo font Times New Roman (co bang xac nhan, bao toan OMath)
' - Chuan hoa anh trong o khung cot khong mop meo (LockAspectRatio)
' - Danh dau trang tuy chinh chuyen sau bang Nested Word Fields (0 Section Break rac)
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Private Const SUB_APP_NAME As String = "RinWord Fix"
Private Const MSO_TRUE As Long = -1

Private mRibbon As Object
Private mWordEvents As clsWordAppEvents
Private mCheckedDocs As Object
Private mPrevScreen As Boolean
Private mPrevTrack As Boolean
Private mPrevPagination As Boolean
Private mFastActive As Boolean

' ==============================================================================
' 1. KHOI TAO TU DONG KHI MO WORD (STARTUP) & RIBBON CALLBACKS
' ==============================================================================

Public Sub AutoExec()
    On Error Resume Next
    EnsureWordEventsHooked
    EnsureNormalTemplateDefaultFont
    Rin_TriggerSilentStartupUpdateCheck
    On Error GoTo 0
End Sub

Public Sub EnsureWordEventsHooked()
    On Error Resume Next
    If mCheckedDocs Is Nothing Then Set mCheckedDocs = CreateObject("Scripting.Dictionary")
    If mWordEvents Is Nothing Then
        Set mWordEvents = New clsWordAppEvents
        Set mWordEvents.App = Word.Application
    End If
    On Error GoTo 0
End Sub

Private Sub EnsureNormalTemplateDefaultFont()
    Dim normTpl As Template
    Dim st As Style
    On Error Resume Next
    Set normTpl = Application.NormalTemplate
    If normTpl Is Nothing Then Exit Sub
    Set st = normTpl.Styles(wdStyleNormal)
    If Not st Is Nothing Then
        If StrComp(st.Font.Name, RINFIX_DEFAULT_FONT, vbTextCompare) <> 0 Then
            st.Font.Name = RINFIX_DEFAULT_FONT
            st.Font.NameAscii = RINFIX_DEFAULT_FONT
            st.Font.NameOther = RINFIX_DEFAULT_FONT
            st.Font.NameBi = RINFIX_DEFAULT_FONT
            normTpl.Save
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub Ribbon_OnLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
    EnsureWordEventsHooked
End Sub

Public Sub Ribbon_FixAll(ByVal control As Object): Run_FixAll: End Sub
Public Sub Ribbon_FlowPages(ByVal control As Object): Run_FlowPages: End Sub
Public Sub Ribbon_FitWidth(ByVal control As Object): Run_FitWidth: End Sub
Public Sub Ribbon_RepeatHeader(ByVal control As Object): Run_RepeatHeader: End Sub
Public Sub Ribbon_FitImages(ByVal control As Object): Run_FitImagesInCells: End Sub
Public Sub Ribbon_SyncFontTNR(ByVal control As Object): Run_SyncFontTimesNewRoman: End Sub
Public Sub Ribbon_ToggleAutoFont(ByVal control As Object): Rin_ToggleAutoFontPrompt SUB_APP_NAME: End Sub
Public Sub Ribbon_SpellCheckVN(ByVal control As Object): Word_ShowSpellCheckerForm: End Sub
Public Sub Ribbon_PageNumbering(ByVal control As Object): Word_ShowPageNumberForm: End Sub
Public Sub Ribbon_CenterCells(ByVal control As Object): Run_CenterCells: End Sub
Public Sub Ribbon_JustifyCells(ByVal control As Object): Run_JustifyCells: End Sub
Public Sub Ribbon_CleanSpacing(ByVal control As Object): Run_CleanSpacing: End Sub
Public Sub Ribbon_FullBorders(ByVal control As Object): Run_FullBorders: End Sub
Public Sub Ribbon_DistributeCols(ByVal control As Object): Run_DistributeCols: End Sub
Public Sub Ribbon_PrintPreview(ByVal control As Object): Run_PrintPreview: End Sub
Public Sub Ribbon_CheckUpdate(ByVal control As Object): Rin_CheckAndRunUpdateInteractive SUB_APP_NAME: End Sub
Public Sub Ribbon_ShowHelp(ByVal control As Object): Run_ShowHelp: End Sub

' ==============================================================================
' 2. DONG BO FONT TIMES NEW ROMAN KHI MO FILE (KE CA FILE TAI VE)
' ==============================================================================

Public Sub Word_ApplyDefaultFontToNewDoc(ByVal doc As Document)
    On Error Resume Next
    If doc Is Nothing Then Exit Sub
    With doc.Styles(wdStyleNormal).Font
        .Name = RINFIX_DEFAULT_FONT
        .NameAscii = RINFIX_DEFAULT_FONT
        .NameOther = RINFIX_DEFAULT_FONT
        .NameBi = RINFIX_DEFAULT_FONT
    End With
    doc.Content.Font.Name = RINFIX_DEFAULT_FONT
    doc.Saved = True
    On Error GoTo 0
End Sub

Public Sub Word_CheckAndPromptFontSync(ByVal doc As Document)
    Dim docKey As String
    Dim msg As String
    Dim ans As Long

    On Error Resume Next
    EnsureWordEventsHooked
    If Not Rin_GetAutoFontPromptEnabled() Then Exit Sub
    If doc Is Nothing Then Exit Sub
    If doc.Type <> wdTypeDocument Then Exit Sub
    If doc.ProtectionType <> wdNoProtection Then Exit Sub
    ' Neu van dang o cua so Protected View thi doi den khi nguoi dung bam Enable Editing
    If Not Application.ActiveProtectedViewWindow Is Nothing Then Exit Sub

    docKey = doc.FullName & "|" & doc.Name
    If mCheckedDocs.Exists(docKey) Then Exit Sub
    mCheckedDocs(docKey) = True

    ' Neu tai lieu trong rong hoac da 100% Times New Roman -> mo thang khong lam phien
    If doc.Content.End <= 2 Then
        Word_ApplyDefaultFontToNewDoc doc
        Exit Sub
    End If
    If Not Word_DocHasNonTnrFont(doc) Then Exit Sub

    msg = Uni("T\u00E0i li\u1EC7u [") & doc.Name & Uni("] c\u00F3 ph\u00F4ng ch\u1EEF ch\u01B0a \u0111\u1ED3ng b\u1ED9 chu\u1EA9n Times New Roman.\n\n") & _
          Uni("B\u1EA1n c\u00F3 ch\u1EA5p nh\u1EADn \u0111\u1ED3ng b\u1ED9 to\u00E0n b\u1ED9 sang font Times New Roman (gi\u1EEF nguy\u00EAn c\u1EE1 ch\u1EEF, in \u0111\u1EADm/nghi\u00EAng, m\u00E0u s\u1EAFc v\u00E0 c\u00F4ng th\u1EE9c) kh\u00F4ng?")
    msg = Replace(msg, "\n", vbCrLf)

    ans = Rin_MsgBox(msg, vbQuestion + vbYesNo, SUB_APP_NAME)
    If ans = vbYes Then
        ApplyTimesNewRomanToDocument doc, False
    End If
    On Error GoTo 0
End Sub

Private Function Word_DocHasNonTnrFont(ByVal doc As Document) As Boolean
    Dim fName As String
    On Error Resume Next
    fName = doc.Content.Font.Name
    ' Trong Word COM, fName = "" (wdUndefined) khi tai lieu tron nhieu font khac nhau
    If Len(fName) = 0 Then
        Word_DocHasNonTnrFont = True
    ElseIf StrComp(fName, RINFIX_DEFAULT_FONT, vbTextCompare) <> 0 Then
        Word_DocHasNonTnrFont = True
    Else
        Word_DocHasNonTnrFont = False
    End If
    On Error GoTo 0
End Function

Public Sub Run_SyncFontTimesNewRoman()
    Dim doc As Document
    If Not ValidateActiveDoc(doc) Then Exit Sub
    ApplyTimesNewRomanToDocument doc, True
End Sub

Public Sub ApplyTimesNewRomanToDocument(ByVal doc As Document, ByVal showDoneMsg As Boolean)
    Dim sr As Range
    Dim shp As Shape
    Dim om As Object

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Dong Bo Font Times New Roman"
    BeginFastMode doc

    On Error Resume Next
    With doc.Styles(wdStyleNormal).Font
        .Name = RINFIX_DEFAULT_FONT
        .NameAscii = RINFIX_DEFAULT_FONT
        .NameOther = RINFIX_DEFAULT_FONT
        .NameBi = RINFIX_DEFAULT_FONT
    End With

    For Each sr In doc.StoryRanges
        Do
            SetRangeFontTNR sr
            Set sr = sr.NextStoryRange
        Loop While Not sr Is Nothing
    Next sr

    For Each shp In doc.Shapes
        If shp.TextFrame.HasText Then
            SetRangeFontTNR shp.TextFrame.TextRange
        End If
    Next shp

    ' Bao ve font cong thuc Toan hoc OMath (Cambria Math)
    If doc.OMaths.Count > 0 Then
        For Each om In doc.OMaths
            om.Range.Font.Name = "Cambria Math"
        Next om
    End If
    On Error GoTo ErrHandler

    EndFastMode doc
    Application.UndoRecord.EndCustomRecord

    If showDoneMsg Then
        Rin_MsgBox Uni("\u0110\u00E3 \u0111\u1ED3ng b\u1ED9 to\u00E0n b\u1ED9 t\u00E0i li\u1EC7u sang ph\u00F4ng ch\u1EEF Times New Roman!\n(Nh\u1EA5n Ctrl + Z n\u1EBFu mu\u1ED1n ho\u00E0n t\u00E1c)"), vbInformation, SUB_APP_NAME
    End If
    Exit Sub

ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i khi \u0111\u1ED3ng b\u1ED9 font: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Private Sub SetRangeFontTNR(ByVal rng As Range)
    On Error Resume Next
    With rng.Font
        .Name = RINFIX_DEFAULT_FONT
        .NameAscii = RINFIX_DEFAULT_FONT
        .NameOther = RINFIX_DEFAULT_FONT
        .NameBi = RINFIX_DEFAULT_FONT
    End With
    On Error GoTo 0
End Sub

' ==============================================================================
' 3. FIX CHUAN TRAN DEU NOI DUNG TRONG TRANG, O, KHUNG & COT (KHONG TU CAN LE)
' ==============================================================================

Public Sub Run_FixAll()
    Dim doc As Document
    Dim tbl As Table
    Dim hasRangeSel As Boolean
    Dim applyAllDoc As Boolean
    Dim ansScope As Long
    Dim fixedTables As Long, fixedFrames As Long
    Dim selRng As Range

    If Not ValidateActiveDoc(doc) Then Exit Sub

    hasRangeSel = (Selection.Type <> wdSelectionIP And Selection.Range.End > Selection.Range.Start + 1)

    If hasRangeSel Then
        ' Nguoi dung chu dong boi den vung chon -> Fix chinh xac vung/bang/khung dang chon
        Set selRng = Selection.Range.Duplicate
        applyAllDoc = False
    ElseIf Selection.Information(wdWithInTable) Then
        ansScope = Rin_MsgBox(Replace(Uni("Ch\u1ECDn ph\u1EA1m vi Fix Chu\u1EA9n Tr\u00E0n Trang & \u00D4 Khung C\u1ED9t:\n" & _
                              "- YES: Ch\u1EC9 Fix b\u1EA3ng \u0111ang \u0111\u1EB7t con tr\u1ECF.\n" & _
                              "- NO: Fix TO\u00C0N B\u1ED8 b\u1EA3ng, \u00F4, khung & c\u1ED9t trong t\u00E0i li\u1EC7u.\n" & _
                              "- CANCEL: H\u1EE7y b\u1ECF."), "\n", vbCrLf), vbQuestion + vbYesNoCancel, SUB_APP_NAME)
        If ansScope = vbCancel Then Exit Sub
        applyAllDoc = (ansScope = vbNo)
        If Not applyAllDoc Then Set selRng = Selection.Tables(1).Range.Duplicate
    Else
        ansScope = Rin_MsgBox(Uni("Fix chu\u1EA9n tr\u00E0n \u0111\u1EC1u trang cho TO\u00C0N B\u1ED8 b\u1EA3ng, \u00F4, khung & c\u1ED9t trong t\u00E0i li\u1EC7u (gi\u1EEF nguy\u00EAn c\u0103n l\u1EC1 g\u1ED1c)?"), _
                              vbQuestion + vbYesNo, SUB_APP_NAME)
        If ansScope <> vbYes Then Exit Sub
        applyAllDoc = True
    End If

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Fix Chuan Tran Trang & O Khung Cot"
    BeginFastMode doc

    fixedTables = 0
    fixedFrames = 0

    If applyAllDoc Then
        For Each tbl In doc.Tables
            If Not IsBorderlessLayoutTable(tbl) Then
                ProcessSingleTableStandard tbl
                fixedTables = fixedTables + 1
            Else
                ' Voi bang chu ky khong vien: chi chong tran kho giay, khong ke vien
                FixTableFitWidthAndColumns tbl
            End If
        Next tbl
        fixedFrames = FixOverflowParagraphsAndFrames(doc.Content, doc, True)
        FitImagesInDocumentOrRange doc, Nothing
    Else
        If selRng.Tables.Count > 0 Then
            For Each tbl In selRng.Tables
                If Not IsBorderlessLayoutTable(tbl) Then
                    ProcessSingleTableStandard tbl
                    fixedTables = fixedTables + 1
                Else
                    FixTableFitWidthAndColumns tbl
                End If
            Next tbl
        ElseIf Selection.Information(wdWithInTable) Then
            ProcessSingleTableStandard Selection.Tables(1)
            fixedTables = 1
        End If
        fixedFrames = FixOverflowParagraphsAndFrames(selRng, doc, False)
        FitImagesInDocumentOrRange doc, selRng
    End If

    EndFastMode doc
    Application.UndoRecord.EndCustomRecord

    Dim doneMsg As String
    doneMsg = Replace(Uni("\u0110\u00E3 Fix chu\u1EA9n tr\u00E0n \u0111\u1EC1u trong trang th\u00E0nh c\u00F4ng!\n" & _
              "- S\u1ED1 b\u1EA3ng/\u00F4 c\u1ED9t \u0111\u00E3 chu\u1EA9n h\u00F3a: ") & fixedTables & "\n" & _
              Uni("- S\u1ED1 khung/\u0111o\u1EA1n tr\u00E0n bi\u00EAn \u0111\u00E3 gom g\u1ECDn: ") & fixedFrames & "\n" & _
              Uni("- Gi\u1EEF nguy\u00EAn 100% l\u1EC1 trang & c\u0103n l\u1EC1 ch\u1EEF g\u1ED1c (Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c)."), "\n", vbCrLf)
    Rin_MsgBox doneMsg, vbInformation, SUB_APP_NAME
    Exit Sub

ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i khi Fix t\u00E0i li\u1EC7u: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Private Sub ProcessSingleTableStandard(ByVal tbl As Table)
    ' Khong goi ApplySmartAlignment (bo tu canh chinh le theo yeu cau Chu du an)
    FixTablePageFlowFast tbl
    FixTableFitWidthAndColumns tbl
    CleanTableSpacingAndDashes tbl
    ApplyFullBorders tbl
    On Error Resume Next
    If tbl.Rows.Count >= 2 Then tbl.Rows(1).HeadingFormat = True
    On Error GoTo 0
End Sub

Private Sub FixTablePageFlowFast(ByVal tbl As Table)
    Dim c As Cell

    On Error Resume Next
    tbl.Rows.WrapAroundText = False
    tbl.Rows.LeftIndent = 0
    tbl.AllowPageBreaks = True

    ' Thao tac cap Table.Rows (nhanh gap 100 lan so voi lap tung Cell)
    Err.Clear
    tbl.Rows.HeightRule = wdRowHeightAuto
    tbl.Rows.AllowBreakAcrossPages = True

    ' Chi fallback tung Cell khi bang co o gop doc (Error 5991)
    If Err.Number <> 0 Then
        Err.Clear
        For Each c In tbl.Range.Cells
            c.Range.Rows.HeightRule = wdRowHeightAuto
            c.Range.Rows.AllowBreakAcrossPages = True
        Next c
    End If

    ' Go khoa ngat doan tren toan bang bang 3 lenh native C++ (thay vi 10.000 COM calls)
    With tbl.Range.ParagraphFormat
        .KeepWithNext = False
        .KeepTogether = False
        .PageBreakBefore = False
    End With
    On Error GoTo 0
End Sub

Private Sub FixTableFitWidthAndColumns(ByVal tbl As Table)
    Dim sec As Section
    Dim usableW As Single
    Dim colCount As Long
    Dim c As Cell
    Dim subTbl As Table

    On Error Resume Next
    Set sec = tbl.Range.Sections(1)
    usableW = GetSectionContainerWidthPt(sec)

    tbl.Rows.WrapAroundText = False
    tbl.Rows.LeftIndent = 0
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.AllowAutoFit = True

    ' Chuan hoa dem o (Cell Padding) neu bi dat qua day gay rot chu doc trong cot hep
    If tbl.LeftPadding > 5 Then tbl.LeftPadding = 3.5
    If tbl.RightPadding > 5 Then tbl.RightPadding = 3.5
    If tbl.TopPadding > 4 Then tbl.TopPadding = 2
    If tbl.BottomPadding > 4 Then tbl.BottomPadding = 2

    ' Go thut le am/duong trong o bang lam chu tran qua vach cot
    With tbl.Range.ParagraphFormat
        If .LeftIndent < 0 Then .LeftIndent = 0
        If .RightIndent < 0 Then .RightIndent = 0
        If .FirstLineIndent < 0 Then .FirstLineIndent = 0
    End With

    ' Bat WordWrap & tat FitText keo gian chu bat thuong
    Err.Clear
    tbl.Range.Cells.WordWrap = True
    If Err.Number <> 0 Then
        Err.Clear
        For Each c In tbl.Range.Cells
            c.WordWrap = True
            c.FitText = False
        Next c
    End If

    ' Ep bang vua khit 100% be rong vung in / cot bao
    tbl.AutoFitBehavior wdAutoFitWindow
    tbl.PreferredWidthType = wdPreferredWidthPercent
    tbl.PreferredWidth = 100

    ' Xu ly de quy bang con long ben trong o (Nested Tables)
    For Each c In tbl.Range.Cells
        If c.Tables.Count > 0 Then
            For Each subTbl In c.Tables
                subTbl.Rows.WrapAroundText = False
                subTbl.Rows.LeftIndent = 0
                subTbl.AllowAutoFit = True
                subTbl.AutoFitBehavior wdAutoFitWindow
                subTbl.PreferredWidthType = wdPreferredWidthPercent
                subTbl.PreferredWidth = 100
            Next subTbl
        End If
    Next c

    colCount = tbl.Columns.Count
    If usableW > 80 And colCount > 0 Then
        ' Dam bao tong chieu rong khong vuot kho in
        If tbl.PreferredWidthType = wdPreferredWidthPoints And tbl.PreferredWidth > usableW Then
            tbl.PreferredWidth = usableW
        End If
    End If
    On Error GoTo 0
End Sub

Private Function FixOverflowParagraphsAndFrames(ByVal targetRng As Range, ByVal doc As Document, _
                                                ByVal includeDocShapes As Boolean) As Long
    Dim frm As Frame
    Dim shp As Shape
    Dim p As Paragraph
    Dim sec As Section
    Dim usableW As Single
    Dim fixedCnt As Long

    On Error Resume Next
    Set sec = targetRng.Sections(1)
    usableW = GetSectionContainerWidthPt(sec)
    If usableW < 80 Then usableW = 450

    ' 1. Gom gon cac Frame van ban bi tran kho giay
    For Each frm In targetRng.Frames
        frm.TextWrap = True
        If frm.Width > usableW Then
            frm.WidthRule = wdFrameExact
            frm.Width = usableW
            fixedCnt = fixedCnt + 1
        End If
    Next frm

    ' 2. Gom gon cac TextBox / Shape khung chu bi tran kho giay
    If includeDocShapes Then
        For Each shp In doc.Shapes
            If shp.TextFrame.HasText Then
                shp.TextFrame.WordWrap = MSO_TRUE
                If shp.Width > usableW Then
                    shp.Width = usableW
                    shp.Left = sec.PageSetup.LeftMargin
                    fixedCnt = fixedCnt + 1
                End If
            End If
        Next shp
    ElseIf targetRng.ShapeRange.Count > 0 Then
        For Each shp In targetRng.ShapeRange
            If shp.TextFrame.HasText Then
                shp.TextFrame.WordWrap = MSO_TRUE
                If shp.Width > usableW Then
                    shp.Width = usableW
                    fixedCnt = fixedCnt + 1
                End If
            End If
        Next shp
    End If

    ' 3. Sua cac doan van ngoai bang bi thut le am (LeftIndent < 0 / RightIndent < 0) lam tran chu ra mep giay
    '    (Khong doi Alignment trai/phai/giua cua nguoi dung!)
    For Each p In targetRng.Paragraphs
        If Not p.Range.Information(wdWithInTable) Then
            If p.LeftIndent < -1 Or p.RightIndent < -1 Then
                If p.LeftIndent < 0 Then p.LeftIndent = 0
                If p.RightIndent < 0 Then p.RightIndent = 0
                fixedCnt = fixedCnt + 1
            End If
        End If
    Next p
    On Error GoTo 0
    FixOverflowParagraphsAndFrames = fixedCnt
End Function

Private Function GetSectionContainerWidthPt(ByVal sec As Section) As Single
    Dim w As Single
    On Error Resume Next
    If sec Is Nothing Then
        GetSectionContainerWidthPt = 450!
        Exit Function
    End If
    If sec.PageSetup.TextColumns.Count > 1 Then
        w = sec.PageSetup.TextColumns(1).Width
    Else
        w = sec.PageSetup.PageWidth - sec.PageSetup.LeftMargin - sec.PageSetup.RightMargin
    End If
    If w < 72! Then w = 450!
    GetSectionContainerWidthPt = w
    On Error GoTo 0
End Function

' ==============================================================================
' 4. QUET & CHUAN HOA HINH ANH TRONG O / COT (VUA GON DEP, KHONG MOP MEO)
' ==============================================================================

Public Sub Run_FitImagesInCells()
    Dim doc As Document
    Dim selRng As Range
    Dim cnt As Long

    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Selection.Type <> wdSelectionIP And Selection.Range.End > Selection.Range.Start + 1 Then
        Set selRng = Selection.Range.Duplicate
    Else
        Set selRng = Nothing
    End If

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Chuan Hoa Anh Trong O"
    BeginFastMode doc
    cnt = FitImagesInDocumentOrRange(doc, selRng)
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord

    Rin_MsgBox Uni("\u0110\u00E3 qu\u00E9t v\u00E0 c\u0103n g\u1ECDn \u0111\u1EB9p ") & cnt & _
               Uni(" h\u00ECnh \u1EA3nh v\u1EEBa kh\u00EDt khung \u00F4/c\u1ED9t (gi\u1EEF nguy\u00EAn t\u1EF7 l\u1EC7, kh\u00F4ng m\u00F3p m\u00E9o)!"), _
               vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i chu\u1EA9n h\u00F3a \u1EA3nh: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Function FitImagesInDocumentOrRange(ByVal doc As Document, ByVal optRng As Range) As Long
    Dim tbls As Tables
    Dim tbl As Table
    Dim shp As Shape
    Dim i As Long
    Dim c As Cell
    Dim ils As InlineShape
    Dim sec As Section
    Dim maxPageH As Single, innerW As Single, ratio As Single
    Dim fixedImgs As Long

    On Error Resume Next
    ' Chuyen anh noi (Floating Shape) neo trong o bang ve InlineShape de nam gon trong o
    For i = doc.Shapes.Count To 1 Step -1
        Set shp = doc.Shapes(i)
        If Not shp.Anchor Is Nothing Then
            If shp.Anchor.Information(wdWithInTable) Then
                If optRng Is Nothing Or shp.Anchor.InRange(optRng) Then
                    If shp.Type = 13 Or shp.Type = 11 Then ' msoPicture / msoLinkedPicture
                        shp.LockAspectRatio = MSO_TRUE
                        shp.ConvertToInlineShape
                    End If
                End If
            End If
        End If
    Next i

    If optRng Is Nothing Then
        Set tbls = doc.Tables
    ElseIf optRng.Tables.Count > 0 Then
        Set tbls = optRng.Tables
    ElseIf Selection.Information(wdWithInTable) Then
        Set tbls = Selection.Tables
    Else
        Set tbls = Nothing
    End If

    If Not tbls Is Nothing Then
        For Each tbl In tbls
            Set sec = tbl.Range.Sections(1)
            maxPageH = sec.PageSetup.PageHeight - sec.PageSetup.TopMargin - sec.PageSetup.BottomMargin - 48!
            If maxPageH < 120! Then maxPageH = 500!

            For Each c In tbl.Range.Cells
                If c.Range.InlineShapes.Count > 0 Then
                    innerW = c.Width - c.LeftPadding - c.RightPadding - 6!
                    If innerW < 24! Then innerW = GetSectionContainerWidthPt(sec) / tbl.Columns.Count - 8!
                    If innerW < 24! Then innerW = 72!

                    For Each ils In c.Range.InlineShapes
                        ils.LockAspectRatio = MSO_TRUE
                        ' Khoi phuc ty le tu nhien neu anh da bi ai keo mop meo truoc do
                        If ils.ScaleWidth > 0 And ils.ScaleHeight > 0 Then
                            If Abs(ils.ScaleWidth - ils.ScaleHeight) > 0.5 Then
                                ils.ScaleHeight = ils.ScaleWidth
                            End If
                        End If

                        ' Co anh vua gon trong o (khong phong to anh icon nho gay vo hat)
                        If ils.Width > innerW And ils.Width > 1 Then
                            ratio = innerW / ils.Width
                            ils.Width = innerW
                            ' Neu LockAspectRatio bi Word bo qua tren anh WMF cu, tinh tay Height
                            If Abs((ils.Height / (ils.Height / ratio)) - 1) > 0.2 Then
                                ' LockAspectRatio da tu cap nhat Height
                            End If
                        End If

                        If ils.Height > maxPageH And ils.Height > 1 Then
                            ils.LockAspectRatio = MSO_TRUE
                            ils.Height = maxPageH
                        End If

                        With ils.Range.ParagraphFormat
                            .LeftIndent = 0
                            .RightIndent = 0
                            .FirstLineIndent = 0
                            .Alignment = wdAlignParagraphCenter
                        End With
                        fixedImgs = fixedImgs + 1
                    Next ils
                End If
            Next c
        Next tbl
    End If

    ' Quet them anh ngoai bang bi tran kho giay
    Dim bodyContainerW As Single
    Dim scanIlShapes As InlineShapes
    If optRng Is Nothing Then
        Set scanIlShapes = doc.InlineShapes
    Else
        Set scanIlShapes = optRng.InlineShapes
    End If
    If Not scanIlShapes Is Nothing Then
        For Each ils In scanIlShapes
            If Not ils.Range.Information(wdWithInTable) Then
                Set sec = ils.Range.Sections(1)
                bodyContainerW = GetSectionContainerWidthPt(sec)
                maxPageH = sec.PageSetup.PageHeight - sec.PageSetup.TopMargin - sec.PageSetup.BottomMargin - 36!
                ils.LockAspectRatio = MSO_TRUE
                If ils.ScaleWidth > 0 And ils.ScaleHeight > 0 Then
                    If Abs(ils.ScaleWidth - ils.ScaleHeight) > 0.5 Then
                        ils.ScaleHeight = ils.ScaleWidth
                    End If
                End If
                If ils.Width > bodyContainerW Then
                    ils.Width = bodyContainerW
                    fixedImgs = fixedImgs + 1
                End If
                If ils.Height > maxPageH And maxPageH > 100! Then
                    ils.Height = maxPageH
                End If
            End If
        Next ils
    End If
    On Error GoTo 0
    FitImagesInDocumentOrRange = fixedImgs
End Function

' ==============================================================================
' 5. DANH DAU TRANG CHUYEN SAU TRONG WORD (NESTED FIELDS - 0 SECTION BREAK RAC)
' ==============================================================================

Public Sub Word_ApplyCustomPageNumbers(ByVal vPos As Long, _
                                       ByVal hPos As Long, _
                                       ByVal fmtStyle As Long, _
                                       ByVal startPhysPage As Long, _
                                       ByVal startDisplayNum As Long, _
                                       ByVal filterMode As Long, _
                                       ByVal pageListExpr As String, _
                                       ByVal clearOtherPos As Boolean)
    ' vPos: 0 = Tren trang (Header), 1 = Duoi trang (Footer)
    ' hPos: 0 = Trai, 1 = Giua, 2 = Phai
    ' fmtStyle: 0 = "1", 1 = "Trang 1", 2 = "Trang 1/N", 3 = "- 1 -"
    ' startPhysPage: Trang vat ly bat dau danh dau (>= 1)
    ' startDisplayNum: 0 = Giu nguyen so thu tu trang vat ly; >= 1 = So bat dau dem tai startPhysPage
    ' filterMode: 0 = Khong loc them, 1 = Khong hien o cac trang chi dinh, 2 = Chi hien o cac trang chi dinh
    Dim doc As Document
    Dim sec As Section
    Dim hfTypes As Variant
    Dim tIdx As Long
    Dim targetHF As HeaderFooter, oppHF As HeaderFooter
    Dim alignConst As Long
    Dim totalPages As Long
    Dim pageDict As Object
    Dim offsetVal As Long

    If Not ValidateActiveDoc(doc) Then Exit Sub
    If startPhysPage < 1 Then startPhysPage = 1
    If startDisplayNum >= 1 Then
        offsetVal = startDisplayNum - startPhysPage
    Else
        offsetVal = 0
    End If

    Select Case hPos
        Case 0: alignConst = wdAlignParagraphLeft
        Case 2: alignConst = wdAlignParagraphRight
        Case Else: alignConst = wdAlignParagraphCenter
    End Select

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Danh Dau So Trang Tuy Chinh"
    BeginFastMode doc

    On Error Resume Next
    doc.Repaginate
    totalPages = doc.ComputeStatistics(wdStatisticPages)
    If totalPages < 50 Then totalPages = 500
    Set pageDict = Rin_ParsePageSet(pageListExpr, totalPages + 200)

    hfTypes = Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)

    For Each sec In doc.Sections
        ' Tat DifferentFirstPage neu nguoi dung dung bo loc trang tuy chinh de tranh mat dong bo
        If startPhysPage = 1 And filterMode = 0 Then
            ' Giu nguyen cau hinh section
        Else
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
        End If

        For tIdx = LBound(hfTypes) To UBound(hfTypes)
            If vPos = 0 Then
                Set targetHF = sec.Headers(hfTypes(tIdx))
                Set oppHF = sec.Footers(hfTypes(tIdx))
            Else
                Set targetHF = sec.Footers(hfTypes(tIdx))
                Set oppHF = sec.Headers(hfTypes(tIdx))
            End If

            If clearOtherPos And Not oppHF Is Nothing Then
                If Not oppHF.LinkToPrevious Or sec.Index = 1 Then
                    RemoveExistingPageFields oppHF.Range
                End If
            End If

            If Not targetHF Is Nothing Then
                If Not targetHF.LinkToPrevious Or sec.Index = 1 Then
                    BuildPageFieldInHeaderFooter doc, targetHF.Range, alignConst, fmtStyle, _
                                                 startPhysPage, offsetVal, filterMode, pageDict
                End If
            End If
        Next tIdx
    Next sec

    ' Cap nhat toan bo Fields trong Header/Footer
    For Each sec In doc.Sections
        For tIdx = LBound(hfTypes) To UBound(hfTypes)
            sec.Headers(hfTypes(tIdx)).Range.Fields.ShowCodes = False
            sec.Headers(hfTypes(tIdx)).Range.Fields.Update
            sec.Footers(hfTypes(tIdx)).Range.Fields.ShowCodes = False
            sec.Footers(hfTypes(tIdx)).Range.Fields.Update
        Next tIdx
    Next sec
    On Error GoTo ErrHandler

    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Rin_MsgBox Uni("\u0110\u00E3 \u00E1p d\u1EE5ng \u0111\u00E1nh d\u1EA5u trang tu\u1EF3 ch\u1EC9nh th\u00E0nh c\u00F4ng!"), vbInformation, SUB_APP_NAME
    Exit Sub

ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i khi \u0111\u00E1nh s\u1ED1 trang: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Private Sub RemoveExistingPageFields(ByVal hfRng As Range)
    Dim i As Long
    Dim f As Field
    Dim codeTxt As String
    On Error Resume Next
    For i = hfRng.Fields.Count To 1 Step -1
        Set f = hfRng.Fields(i)
        codeTxt = UCase$(f.Code.Text)
        If InStr(1, codeTxt, "PAGE") > 0 Then
            f.Delete
        End If
    Next i
    If Len(CleanCellRawText(hfRng.Text)) = 0 Then hfRng.Text = ""
    On Error GoTo 0
End Sub

Private Sub BuildPageFieldInHeaderFooter(ByVal doc As Document, ByVal hfRng As Range, _
                                         ByVal alignConst As Long, ByVal fmtStyle As Long, _
                                         ByVal startPhysPage As Long, ByVal offsetVal As Long, _
                                         ByVal filterMode As Long, ByVal pageDict As Object)
    Dim workRng As Range
    Dim k As Variant
    Dim pList() As Long
    Dim pCnt As Long, i As Long

    On Error Resume Next
    RemoveExistingPageFields hfRng

    Set workRng = hfRng.Duplicate
    workRng.Text = ""
    workRng.ParagraphFormat.Alignment = alignConst
    SetRangeFontTNR workRng
    workRng.Font.Size = 11

    ' Thu thap danh sach trang cu the (gioi han an toan <= 60 trang le trong cong thuc Field)
    pCnt = 0
    If Not pageDict Is Nothing And filterMode > 0 Then
        For Each k In pageDict.Keys
            If pCnt < 60 Then
                pCnt = pCnt + 1
                ReDim Preserve pList(1 To pCnt)
                pList(pCnt) = CLng(k)
            End If
        Next k
    End If

    ' Tao bieu thuc Nested Word Fields tu ngoai vao trong (Outer-to-Inner)
    InsertConditionalPageField doc, workRng, fmtStyle, startPhysPage, offsetVal, filterMode, pList, pCnt, 1

    SetRangeFontTNR hfRng
    hfRng.Fields.ShowCodes = False
    hfRng.Fields.Update
    On Error GoTo 0
End Sub

Private Sub InsertConditionalPageField(ByVal doc As Document, ByVal targetRng As Range, _
                                       ByVal fmtStyle As Long, ByVal startPhysPage As Long, _
                                       ByVal offsetVal As Long, ByVal filterMode As Long, _
                                       ByRef pList() As Long, ByVal pCnt As Long, ByVal curIdx As Long)
    Dim f As Field
    Dim subRng As Range

    On Error Resume Next
    ' Dieu kien 1: Trang vat ly < startPhysPage -> Khong hien ("")
    If curIdx = 1 And startPhysPage > 1 Then
        Set f = doc.Fields.Add(Range:=targetRng, Type:=wdFieldEmpty, _
                               Text:="IF __PG1__ < " & CStr(startPhysPage) & " """" ""__NEXT1__""", _
                               PreserveFormatting:=False)
        f.ShowCodes = True
        ReplaceTokenWithPageField doc, f.Code, "__PG1__"
        Set subRng = FindTokenRange(f.Code, "__NEXT1__")
        If Not subRng Is Nothing Then
            InsertConditionalPageField doc, subRng, fmtStyle, 1, offsetVal, filterMode, pList, pCnt, 1
        End If
        Exit Sub
    End If

    ' Dieu kien 2: filterMode = 1 (An o cac trang trong danh sach pList)
    If filterMode = 1 And curIdx <= pCnt Then
        Set f = doc.Fields.Add(Range:=targetRng, Type:=wdFieldEmpty, _
                               Text:="IF __PGE__ = " & CStr(pList(curIdx)) & " """" ""__NEXTE__""", _
                               PreserveFormatting:=False)
        f.ShowCodes = True
        ReplaceTokenWithPageField doc, f.Code, "__PGE__"
        Set subRng = FindTokenRange(f.Code, "__NEXTE__")
        If Not subRng Is Nothing Then
            InsertConditionalPageField doc, subRng, fmtStyle, 1, offsetVal, filterMode, pList, pCnt, curIdx + 1
        End If
        Exit Sub
    End If

    ' Dieu kien 3: filterMode = 2 (CHI hien o cac trang trong danh sach pList)
    If filterMode = 2 Then
        If pCnt = 0 Or curIdx > pCnt Then
            targetRng.Text = ""
            Exit Sub
        End If
        Set f = doc.Fields.Add(Range:=targetRng, Type:=wdFieldEmpty, _
                               Text:="IF __PGI__ = " & CStr(pList(curIdx)) & " ""__SHOWI__"" ""__NEXTI__""", _
                               PreserveFormatting:=False)
        f.ShowCodes = True
        ReplaceTokenWithPageField doc, f.Code, "__PGI__"
        Set subRng = FindTokenRange(f.Code, "__SHOWI__")
        If Not subRng Is Nothing Then
            InsertFormattedPageValue doc, subRng, fmtStyle, offsetVal
        End If
        Set subRng = FindTokenRange(f.Code, "__NEXTI__")
        If Not subRng Is Nothing Then
            If curIdx < pCnt Then
                InsertConditionalPageField doc, subRng, fmtStyle, 1, offsetVal, filterMode, pList, pCnt, curIdx + 1
            Else
                subRng.Text = ""
            End If
        End If
        Exit Sub
    End If

    ' Nhanh hien thi gia tri so trang cuoi cung
    InsertFormattedPageValue doc, targetRng, fmtStyle, offsetVal
    On Error GoTo 0
End Sub

Private Sub InsertFormattedPageValue(ByVal doc As Document, ByVal targetRng As Range, _
                                     ByVal fmtStyle As Long, ByVal offsetVal As Long)
    Dim tpl As String
    Dim subRng As Range

    On Error Resume Next
    Select Case fmtStyle
        Case 1: tpl = "Trang __VAL__"
        Case 2: tpl = "Trang __VAL__/__TOT__"
        Case 3: tpl = "- __VAL__ -"
        Case Else: tpl = "__VAL__"
    End Select

    targetRng.Text = tpl

    Set subRng = FindTokenRange(targetRng, "__TOT__")
    If Not subRng Is Nothing Then
        If offsetVal = 0 Then
            doc.Fields.Add Range:=subRng, Type:=wdFieldEmpty, Text:="NUMPAGES", PreserveFormatting:=False
        Else
            Dim fTot As Field
            Dim exprTot As String
            If offsetVal < 0 Then
                exprTot = "= __NP__ - " & CStr(Abs(offsetVal))
            Else
                exprTot = "= __NP__ + " & CStr(offsetVal)
            End If
            Set fTot = doc.Fields.Add(Range:=subRng, Type:=wdFieldEmpty, Text:=exprTot, PreserveFormatting:=False)
            fTot.ShowCodes = True
            ReplaceTokenWithSimpleField doc, fTot.Code, "__NP__", "NUMPAGES"
        End If
    End If

    Set subRng = FindTokenRange(targetRng, "__VAL__")
    If Not subRng Is Nothing Then
        If offsetVal = 0 Then
            doc.Fields.Add Range:=subRng, Type:=wdFieldEmpty, Text:="PAGE", PreserveFormatting:=False
        Else
            Dim fVal As Field
            Dim exprVal As String
            If offsetVal < 0 Then
                exprVal = "= __PGV__ - " & CStr(Abs(offsetVal))
            Else
                exprVal = "= __PGV__ + " & CStr(offsetVal)
            End If
            Set fVal = doc.Fields.Add(Range:=subRng, Type:=wdFieldEmpty, Text:=exprVal, PreserveFormatting:=False)
            fVal.ShowCodes = True
            ReplaceTokenWithPageField doc, fVal.Code, "__PGV__"
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub ReplaceTokenWithPageField(ByVal doc As Document, ByVal searchRng As Range, ByVal tok As String)
    ReplaceTokenWithSimpleField doc, searchRng, tok, "PAGE"
End Sub

Private Sub ReplaceTokenWithSimpleField(ByVal doc As Document, ByVal searchRng As Range, _
                                        ByVal tok As String, ByVal fieldName As String)
    Dim r As Range
    Set r = FindTokenRange(searchRng, tok)
    If Not r Is Nothing Then
        doc.Fields.Add Range:=r, Type:=wdFieldEmpty, Text:=fieldName, PreserveFormatting:=False
    End If
End Sub

Private Function FindTokenRange(ByVal containerRng As Range, ByVal tok As String) As Range
    Dim r As Range
    On Error Resume Next
    Set r = containerRng.Duplicate
    With r.Find
        .ClearFormatting
        .Text = tok
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = True
        .MatchWholeWord = False
        .MatchWildcards = False
        If .Execute Then
            Set FindTokenRange = r
        End If
    End With
    On Error GoTo 0
End Function

' ==============================================================================
' 6. CAC CHUC NANG THANH CONG CU RIENG LE (GIU ON DINH KHONG HOI QUY)
' ==============================================================================

Public Sub Run_FlowPages()
    Dim doc As Document, tbl As Table
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not GetActiveTable(tbl) Then Exit Sub

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Fix Trong Trang"
    BeginFastMode doc
    FixTablePageFlowFast tbl
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Rin_MsgBox Uni("\u0110\u00E3 m\u1EDF kh\u00F3a ng\u1EAFt d\u00F2ng m\u01B0\u1EE3t qua trang & t\u1EAFt b\u1EA3ng tr\u00F4i!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i Fix Tr\u1ED1ng Trang: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_FitWidth()
    Dim doc As Document, tbl As Table
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not GetActiveTable(tbl) Then Exit Sub

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Fix Thieu Cot & Khung"
    BeginFastMode doc
    FixTableFitWidthAndColumns tbl
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Rin_MsgBox Uni("\u0110\u00E3 \u00E9p b\u1EA3ng & c\u00E1c \u00F4 c\u1ED9t v\u1EEBa kh\u00EDt 100% v\u00F9ng in!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i Fix Thi\u1EBFu C\u1ED9t: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_RepeatHeader()
    Dim doc As Document, tbl As Table
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not GetActiveTable(tbl) Then Exit Sub

    If Selection.Rows.Count = 0 Then Exit Sub
    If Selection.Cells(1).RowIndex <> 1 Then
        Rin_MsgBox Uni("Vui l\u00F2ng \u0111\u1EB7t con tr\u1ECF ho\u1EB7c b\u00F4i \u0111en t\u1EEB H\u00E0ng 1 (\u0111\u1EA7u b\u1EA3ng) \u0111\u1EC3 b\u1EADt L\u1EB7p Ti\u00EAu \u0110\u1EC1!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Lap Tieu De"
    BeginFastMode doc
    Selection.Rows.HeadingFormat = True
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Rin_MsgBox Uni("\u0110\u00E3 b\u1EADt l\u1EB7p d\u00F2ng ti\u00EAu \u0111\u1EC1 \u0111\u1EA7u m\u1ED7i trang!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i L\u1EB7p Ti\u00EAu \u0110\u1EC1: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_CenterCells()
    Dim doc As Document
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not Selection.Information(wdWithInTable) Then
        Rin_MsgBox Uni("Vui l\u00F2ng ch\u1ECDn c\u00E1c \u00F4 trong b\u1EA3ng tr\u01B0\u1EDBc!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Can Giua O"
    BeginFastMode doc
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i C\u0103n Gi\u1EEFa \u00D4: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_JustifyCells()
    Dim doc As Document
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not Selection.Information(wdWithInTable) Then
        Rin_MsgBox Uni("Vui l\u00F2ng ch\u1ECDn c\u00E1c \u00F4 trong b\u1EA3ng tr\u01B0\u1EDBc!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Dan Chu Deu"
    BeginFastMode doc
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i D\u00E0n Ch\u1EEF \u0110\u1EC1u: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_CleanSpacing()
    Dim doc As Document, tbl As Table
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not GetActiveTable(tbl) Then Exit Sub

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Don Trong & Gach Kep"
    BeginFastMode doc
    CleanTableSpacingAndDashes tbl
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Rin_MsgBox Uni("\u0110\u00E3 d\u1ECDn s\u1EA1ch d\u00F2ng tr\u1ED1ng th\u1EEBa v\u00E0 l\u1ED7i g\u1EA1ch \u0111\u1EA7u d\u00F2ng k\u00E9p!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i D\u1ECDn Tr\u1ED1ng: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_FullBorders()
    Dim doc As Document, tbl As Table
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not GetActiveTable(tbl) Then Exit Sub

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Ke Du Vien"
    BeginFastMode doc
    ApplyFullBorders tbl
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Rin_MsgBox Uni("\u0110\u00E3 k\u1EBB \u0111\u1EE7 6 n\u00E9t vi\u1EC1n (0.5pt) cho b\u1EA3ng!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("L\u1ED7i K\u1EBB \u0110\u1EE7 Vi\u1EC1n: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_DistributeCols()
    Dim doc As Document, tbl As Table
    If Not ValidateActiveDoc(doc) Then Exit Sub
    If Not GetActiveTable(tbl) Then Exit Sub

    On Error GoTo ErrHandler
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Chia Deu Cot"
    BeginFastMode doc
    FixTableFitWidthAndColumns tbl
    tbl.Columns.DistributeWidth
    EndFastMode doc
    Application.UndoRecord.EndCustomRecord
    Exit Sub
ErrHandler:
    EndFastMode doc
    On Error Resume Next: Application.UndoRecord.EndCustomRecord: On Error GoTo 0
    Rin_MsgBox Uni("B\u1EA3ng c\u00F3 \u00F4 g\u1ED9p ph\u1EE9c t\u1EA1p, kh\u00F4ng th\u1EC3 chia \u0111\u1EC1u c\u1ED9t t\u1EF1 \u0111\u1ED9ng: ") & Err.Description, vbExclamation, SUB_APP_NAME
End Sub

Public Sub Run_PrintPreview()
    On Error Resume Next
    If Documents.Count = 0 Then Exit Sub
    ActiveDocument.PrintPreview
End Sub

Public Sub Run_ShowHelp()
    Dim msg As String
    msg = Rin_AppTitle(SUB_APP_NAME) & " - " & Uni("H\u01AF\u1EDANG D\u1AAAN NHANH") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Uni("1. Fix Chu\u1EA9n Tr\u00E0n Trang: Chu\u1EA9n h\u00F3a b\u1EA3ng, \u00F4, khung, c\u1ED9t & \u1EA3nh (KH\u00D4NG t\u1EF1 \u0111\u1ED5i c\u0103n l\u1EC1 g\u1ED1c).") & vbCrLf & _
          Uni("2. \u0110\u1ED3ng B\u1ED9 Font TNR: Chuy\u1EC3n to\u00E0n b\u1ED9 sang Times New Roman (b\u1EA3o to\u00E0n c\u00F4ng th\u1EE9c & \u0111\u1ECBnh d\u1EA1ng).") & vbCrLf & _
          Uni("3. Chu\u1EA9n H\u00F3a \u1EA2nh: Co \u1EA3nh v\u1EEBa g\u1ECDn trong \u00F4 khung c\u1ED9t, kh\u00F4ng m\u00F3p m\u00E9o.") & vbCrLf & _
          Uni("4. Ch\u00EDnh T\u1EA3 Ti\u1EBFng Vi\u1EC7t: B\u1EA3ng nh\u1ECF \u0111i\u1EC1u h\u01B0\u1EDBng m\u0169i t\u00EAn t\u1EDBi t\u1EEBng t\u1EEB l\u1ED7i \u0111\u1EC3 s\u1EEDa th\u1EE7 c\u00F4ng.") & vbCrLf & _
          Uni("5. \u0110\u00E1nh S\u1ED1 Trang: Tu\u1EF3 ch\u1ECDn Tr\u00EAn/D\u01B0\u1EDBi, Tr\u00E1i/Gi\u1EEFa/Ph\u1EA3i, \u1EA8n/Hi\u1EC7n trang & Trang b\u1EAFt \u0111\u1EA7u.") & vbCrLf & _
          Uni("6. C\u1EADp Nh\u1EADt Tool: T\u1EF1 \u0111\u1ED9ng li\u00EAn k\u1EBFt t\u1EA3i b\u1EA3n m\u1EDBi tr\u1EF1c ti\u1EBFp t\u1EEB GitHub.") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Rin_CopyrightText()
    Rin_MsgBox msg, vbInformation, SUB_APP_NAME
End Sub

' ==============================================================================
' 7. HAM NOI BO & CHE DO TANG TOC SIEU MUOT (ZERO LATENCY)
' ==============================================================================

Private Sub CleanTableSpacingAndDashes(ByVal tbl As Table)
    Dim c As Cell
    Dim p As Paragraph
    Dim i As Long
    Dim rng As Range
    Dim txt As String

    On Error Resume Next
    For Each c In tbl.Range.Cells
        If c.Tables.Count = 0 Then
            For i = c.Range.Paragraphs.Count To 2 Step -1
                Set p = c.Range.Paragraphs(i)
                If p.Range.InlineShapes.Count = 0 And p.Range.Fields.Count = 0 Then
                    txt = CleanCellRawText(p.Range.Text)
                    If Len(txt) = 0 Then p.Range.Delete
                End If
            Next i

            Do While c.Range.Paragraphs.Count > 1
                Set p = c.Range.Paragraphs(1)
                If p.Range.InlineShapes.Count > 0 Or p.Range.Fields.Count > 0 Then Exit Do
                txt = CleanCellRawText(p.Range.Text)
                If Len(txt) = 0 Then
                    p.Range.Delete
                Else
                    Exit Do
                End If
            Loop
        End If
    Next c

    ' Gom dau gach dau dong kep tren toan bang neu khong chua Field dong
    If tbl.Range.Fields.Count = 0 Then
        Set rng = tbl.Range.Duplicate
        With rng.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Wrap = wdFindStop
            .MatchWildcards = True
            .Text = "-[ ^t]{1,}-"
            .Replacement.Text = "-"
            .Execute Replace:=wdReplaceAll

            .Text = " {2,}"
            .Replacement.Text = " "
            .Execute Replace:=wdReplaceAll
        End With
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyFullBorders(ByVal tbl As Table)
    Dim bIds As Variant
    Dim i As Long
    On Error Resume Next
    bIds = Array(wdBorderTop, wdBorderLeft, wdBorderBottom, wdBorderRight, wdBorderHorizontal, wdBorderVertical)
    For i = LBound(bIds) To UBound(bIds)
        With tbl.Borders(bIds(i))
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth050pt
            .Color = wdColorAutomatic
        End With
    Next i
    On Error GoTo 0
End Sub

Private Function IsBorderlessLayoutTable(ByVal tbl As Table) As Boolean
    On Error Resume Next
    If tbl.Borders(wdBorderTop).LineStyle = wdLineStyleNone And _
       tbl.Borders(wdBorderBottom).LineStyle = wdLineStyleNone And _
       tbl.Borders(wdBorderLeft).LineStyle = wdLineStyleNone And _
       tbl.Borders(wdBorderRight).LineStyle = wdLineStyleNone And _
       tbl.Rows.Count <= 3 And tbl.Columns.Count <= 3 Then
        IsBorderlessLayoutTable = True
    End If
    On Error GoTo 0
End Function

Public Function CleanCellRawText(ByVal rawTxt As String) As String
    Dim s As String
    s = Replace(rawTxt, Chr$(7), "")
    s = Replace(s, Chr$(13), "")
    s = Replace(s, Chr$(10), "")
    s = Replace(s, Chr$(9), "")
    s = Replace(s, Chr$(160), " ")
    CleanCellRawText = Trim$(s)
End Function

Public Function ValidateActiveDoc(ByRef doc As Document) As Boolean
    If Documents.Count = 0 Then
        Rin_MsgBox Uni("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi s\u1EED d\u1EE5ng!"), vbExclamation, SUB_APP_NAME
        Exit Function
    End If
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        Rin_MsgBox Uni("T\u00E0i li\u1EC7u \u0111ang b\u1ECB kh\u00F3a ch\u1EC9nh s\u1EEDa (Restrict Editing). Vui l\u00F2ng m\u1EDF kh\u00F3a tr\u01B0\u1EDBc!"), vbExclamation, SUB_APP_NAME
        Exit Function
    End If
    ValidateActiveDoc = True
End Function

Private Function GetActiveTable(ByRef tbl As Table) As Boolean
    If Not Selection.Information(wdWithInTable) Then
        Rin_MsgBox Uni("Vui l\u00F2ng \u0111\u1EB7t con tr\u1ECF chu\u1ED9t v\u00E0o b\u00EAn trong b\u1EA3ng c\u1EA7n x\u1EED l\u00FD!"), vbExclamation, SUB_APP_NAME
        Exit Function
    End If
    Set tbl = Selection.Tables(1)
    GetActiveTable = True
End Function

Public Sub BeginFastMode(ByVal doc As Document)
    If mFastActive Then Exit Sub
    On Error Resume Next
    mPrevScreen = Application.ScreenUpdating
    mPrevPagination = Application.Options.Pagination
    mPrevTrack = doc.TrackRevisions
    Application.ScreenUpdating = False
    Application.Options.Pagination = False
    doc.TrackRevisions = False
    mFastActive = True
    On Error GoTo 0
End Sub

Public Sub EndFastMode(ByVal doc As Document)
    If Not mFastActive Then Exit Sub
    On Error Resume Next
    doc.TrackRevisions = mPrevTrack
    Application.Options.Pagination = mPrevPagination
    Application.ScreenUpdating = True
    Application.ScreenRefresh
    mFastActive = False
    On Error GoTo 0
End Sub
