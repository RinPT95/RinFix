Attribute VB_Name = "modRinWordFix"
Option Explicit

' ==============================================================================
' RinWord Fix v2.0.2 (RinFix Office Suite) - Word Add-in Bang Bieu & So Trang
'   - [LOCKED & SIGNED] 10 chuc nang sua bang bieu v1.1.0 giu nguyen 100%
'   - [v2.0.0] Hop thoai frmWordPageNumbers (0 loi Error 438, 0 loi Type Mismatch,
'              chuan Unicode + High-DPI), Cap Nhat truc tuyen & Ban Quyen
' ==============================================================================

#If VBA7 Then
    Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal lpText As LongPtr, _
        ByVal lpCaption As LongPtr, _
        ByVal uType As Long) As Long
    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
#Else
    Private Declare Function MessageBoxW Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal lpText As Long, _
        ByVal lpCaption As Long, _
        ByVal uType As Long) As Long
    Private Declare Function GetActiveWindow Lib "user32" () As Long
#End If

Public Const APP_NAME As String = "RinWord Fix"
Public Const APP_USER_AGENT As String = "RinWordFix"
Public Const APP_VERSION As String = "2.0.2"
Public Const APP_RELEASE_DATE As String = "21/12/2026"
Public Const APP_AUTHOR As String = "Copyright (c) Tien Pham"
Public Const APP_WEBSITE As String = "https://rinpt95.github.io/app/"
Public Const APP_FACEBOOK As String = "https://www.facebook.com/rinnpham.81/"
Public Const APP_UPDATE_JSON_URL As String = "https://rinpt95.github.io/app/data/apps.json"
Public Const APP_UPDATE_FALLBACK_URL As String = "https://api.github.com/repos/RinPT95/RinFix/releases/latest"
Public Const APP_PAGE_URL As String = "https://rinpt95.github.io/app/?app=rinfix"
Public Const APP_ID_ON_SITE As String = "rinfix"

Private Const MB_OK As Long = 0
Private Const MB_YESNO As Long = 4
Private Const MB_YESNOCANCEL As Long = 3
Private Const MB_ICONINFORMATION As Long = 64
Private Const MB_ICONQUESTION As Long = 32
Private Const MB_ICONWARNING As Long = 48
Private Const IDYES As Long = 6
Private Const IDNO As Long = 7
Private Const IDCANCEL As Long = 2

Private Const WD_NO_PROTECTION As Long = -1
Private Const WD_WITH_IN_TABLE As Long = 12
Private Const WD_ALIGN_LEFT As Long = 0
Private Const WD_ALIGN_CENTER As Long = 1
Private Const WD_ALIGN_RIGHT As Long = 2
Private Const WD_ALIGN_JUSTIFY As Long = 3
Private Const WD_VALIGN_TOP As Long = 0
Private Const WD_VALIGN_CENTER As Long = 1
Private Const WD_AUTOFIT_WINDOW As Long = 2
Private Const WD_PREF_WIDTH_AUTO As Long = 1
Private Const WD_PREF_WIDTH_PERCENT As Long = 2
Private Const WD_PREF_WIDTH_POINTS As Long = 3
Private Const WD_ROW_HEIGHT_AUTO As Long = 0
Private Const WD_ROW_ALIGN_CENTER As Long = 1
Private Const WD_LINESPACE_SINGLE As Long = 0
Private Const WD_LINE_STYLE_NONE As Long = 0
Private Const WD_LINE_STYLE_SINGLE As Long = 1
Private Const WD_LINE_WIDTH_050PT As Long = 4
Private Const WD_COLOR_AUTO As Long = -16777216
Private Const WD_BORDER_TOP As Long = -1
Private Const WD_BORDER_LEFT As Long = -2
Private Const WD_BORDER_BOTTOM As Long = -3
Private Const WD_BORDER_RIGHT As Long = -4
Private Const WD_BORDER_HORIZ As Long = -5
Private Const WD_BORDER_VERT As Long = -6
Private Const WD_PRINT_VIEW As Long = 3
Private Const WD_HEADER_FOOTER_PRIMARY As Long = 1
Private Const WD_FIELD_PAGE As Long = 33
Private Const WD_FIELD_NUMPAGES As Long = 26

Public gWordRibbon As IRibbonUI
Public gWordRibbonLoaded As Boolean
Private mPrevScreenUpdating As Boolean
Private mPrevTrackRevisions As Boolean
Private mFastModeActive As Boolean

' ==============================================================================
' PHAN 1: KHOI TAO ADD-IN & RIBBON CALLBACKS
' ==============================================================================

Public Sub AutoExec()
    On Error Resume Next
End Sub

Public Sub Ribbon_OnLoad(ribbon As IRibbonUI)
    On Error Resume Next
    Set gWordRibbon = ribbon
    gWordRibbonLoaded = True
End Sub

Public Sub Ribbon_FixAll(control As IRibbonControl)
    WordFix_AllInOne
End Sub

Public Sub Ribbon_FlowPages(control As IRibbonControl)
    WordFix_FlowAcrossPages
End Sub

Public Sub Ribbon_FitWidth(control As IRibbonControl)
    WordFix_FitPageWidth
End Sub

Public Sub Ribbon_RepeatHeader(control As IRibbonControl)
    WordFix_RepeatHeader
End Sub

Public Sub Ribbon_CenterCells(control As IRibbonControl)
    WordFix_CenterCells
End Sub

Public Sub Ribbon_JustifyCells(control As IRibbonControl)
    WordFix_JustifyCells
End Sub

Public Sub Ribbon_CleanSpacing(control As IRibbonControl)
    WordFix_CleanCellSpacing
End Sub

Public Sub Ribbon_DistributeCols(control As IRibbonControl)
    WordFix_DistributeColumns
End Sub

Public Sub Ribbon_FullBorders(control As IRibbonControl)
    WordFix_FullBorders
End Sub

Public Sub Ribbon_PrintPreview(control As IRibbonControl)
    WordFix_PrintPreview
End Sub

Public Sub Ribbon_PageNumbers(control As IRibbonControl)
    WordFix_PageNumbers
End Sub

Public Sub Ribbon_CheckUpdate(control As IRibbonControl)
    WordFix_CheckUpdate
End Sub

Public Sub Ribbon_About(control As IRibbonControl)
    WordFix_About
End Sub

Public Sub Ribbon_ShowHelp(control As IRibbonControl)
    WordFix_ShowHelp
End Sub

' ==============================================================================
' PHAN 2: CAC CHUC NANG CHINH - [LOCKED & SIGNED v1.1.0] + [v2.0.0]
' ==============================================================================

Public Sub WordFix_AllInOne()
    Dim doc As Document
    Dim tablesToFix As Collection
    Dim ansAlign As Long
    Dim tbl As Table
    Dim fixedCount As Long
    Dim skippedLayoutCount As Long
    Dim isBorderless As Boolean

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    Set tablesToFix = ResolveTargetTables(doc, Unesc("Fix To\u00E0n B\u1ED9 B\u1EA3ng (1-Click)"))
    If tablesToFix Is Nothing Then Exit Sub
    If tablesToFix.Count = 0 Then Exit Sub

    ansAlign = MsgBoxUni( _
        Unesc("Ch\u1ECDn ch\u1EBF \u0111\u1ED9 c\u0103n ch\u1EC9nh ch\u1EEF cho b\u1EA3ng:") & vbCrLf & vbCrLf & _
        Unesc("\u2022 YES (Khuy\u00EAn d\u00F9ng): C\u0103n ch\u1EEF th\u00F4ng minh \u2014 Ti\u00EAu \u0111\u1EC1 & c\u1ED9t ng\u1EAFn (TT, \u0110\u00E1nh gi\u00E1...) c\u0103n CH\u00CDNH GI\u1EEEA; c\u1ED9t n\u1ED9i dung d\u00E0i t\u1EF1 \u0111\u1ED9ng D\u00C0N \u0110\u1EC0U 2 BI\u00CAN (Justify) + gi\u1EEF nguy\u00EAn in \u0111\u1EADm/nghi\u00EAng.") & vbCrLf & _
        Unesc("\u2022 NO: Gi\u1EEF nguy\u00EAn c\u0103n l\u1EC1 ch\u1EEF hi\u1EC7n t\u1EA1i, ch\u1EC9 s\u1EEDa l\u1ED7i tr\u1ED1ng trang, nh\u1EA3y \u0111\u1EC1u h\u00E0ng, v\u1EEBa kh\u1ED5 gi\u1EA5y (h\u1EBFt thi\u1EBFu c\u1ED9t/h\u00E0ng), l\u1EB7p ti\u00EAu \u0111\u1EC1 & k\u1EBB \u0111\u1EE7 vi\u1EC1n.") & vbCrLf & _
        Unesc("\u2022 CANCEL: H\u1EE7y b\u1ECF."), _
        MB_YESNOCANCEL + MB_ICONQUESTION, Unesc("RinWord Fix - Ki\u1EC3u C\u0103n Ch\u1EEF"))

    If ansAlign = IDCANCEL Then Exit Sub

    BeginFastMode doc, "RinWord Fix - Fix Toan Bo Bang"
    On Error GoTo ErrHandler

    fixedCount = 0
    skippedLayoutCount = 0
    For Each tbl In tablesToFix
        isBorderless = IsBorderlessLayoutTable(tbl)
        FixFitWidthCore tbl
        If isBorderless And tablesToFix.Count > 1 Then
            ' Bang khong vien (nhu khoi ky ten / tieu ngu) -> chi giu vua kho giay, khong ke vien hay lap tieu de
            FixFlowAcrossPagesCore tbl, False
            skippedLayoutCount = skippedLayoutCount + 1
        Else
            FixFlowAcrossPagesCore tbl, True
            CleanCellSpacingCore tbl, True
            If ansAlign = IDYES Then
                SmartAlignTableCore tbl
            End If
            FixBordersCore tbl
            fixedCount = fixedCount + 1
        End If
        DoEvents
    Next tbl

    EndFastMode doc

    Dim extraNote As String
    If skippedLayoutCount > 0 Then
        extraNote = vbCrLf & Unesc("\u2022 \u0110\u00E3 t\u1EF1 \u0111\u1ED9ng gi\u1EEF nguy\u00EAn ki\u1EC3u kh\u00F4ng vi\u1EC1n cho ") & skippedLayoutCount & Unesc(" b\u1EA3ng b\u1ED1 c\u1EE5c (kh\u1ED1i ch\u1EEF k\u00FD / ti\u00EAu ng\u1EEF).")
    Else
        extraNote = ""
    End If

    MsgBoxUni _
        Unesc("\u0110\u00C3 FIX HO\u00C0N CH\u1EC8NH ") & fixedCount & Unesc(" B\u1EA2NG D\u1EEE LI\u1EC6U TRONG T\u00C0I LI\u1EC6U!") & vbCrLf & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 t\u1EAFt ch\u1EBF \u0111\u1ED9 b\u1EA3ng tr\u00F4i & m\u1EDF kh\u00F3a ng\u1EAFt d\u00F2ng m\u01B0\u1EE3t qua trang (h\u1ED7 tr\u1EE3 c\u1EA3 \u00F4 g\u1ED9p d\u1ECDc, h\u1EBFt tr\u1ED1ng cu\u1ED1i trang, h\u1EBFt thi\u1EBFu h\u00E0ng).") & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 \u00E9p v\u1EEBa kh\u00EDt 100% kh\u1ED5 gi\u1EA5y (h\u1EBFt thi\u1EBFu c\u1ED9t / tr\u00E0n l\u1EC1).") & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 b\u1EADt t\u1EF1 \u0111\u1ED9ng l\u1EB7p d\u00F2ng ti\u00EAu \u0111\u1EC1 \u1EDF \u0111\u1EA7u m\u1ED7i trang in.") & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 d\u1ECDn d\u00F2ng tr\u1ED1ng \u0111\u1EA7u/cu\u1ED1i \u00F4, s\u1EEDa g\u1EA1ch \u0111\u1EA7u d\u00F2ng k\u00E9p & k\u1EBB \u0111\u1EE7 vi\u1EC1n b\u1EA3ng.") & extraNote & vbCrLf & vbCrLf & _
        Unesc("M\u1EB9o: N\u1EBFu mu\u1ED1n quay l\u1EA1i tr\u1EA1ng th\u00E1i c\u0169 ngay l\u1EADp t\u1EE9c, b\u1EA1n ch\u1EC9 c\u1EA7n nh\u1EA5n Ctrl + Z!"), _
        MB_OK + MB_ICONINFORMATION, Unesc("RinWord Fix - Ho\u00E0n T\u1EA5t")
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi ch\u1EA1y Fix To\u00E0n B\u1ED9 B\u1EA3ng: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_FlowAcrossPages()
    Dim doc As Document
    Dim tablesToFix As Collection
    Dim tbl As Table
    Dim fixedCount As Long

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    Set tablesToFix = ResolveTargetTables(doc, Unesc("Fix Tr\u1ED1ng Trang & Ch\u1EA3y \u0110\u1EC1u H\u00E0ng"))
    If tablesToFix Is Nothing Then Exit Sub
    If tablesToFix.Count = 0 Then Exit Sub

    BeginFastMode doc, "RinWord Fix - Fix Trong Trang"
    On Error GoTo ErrHandler

    fixedCount = 0
    For Each tbl In tablesToFix
        FixFlowAcrossPagesCore tbl, Not IsBorderlessLayoutTable(tbl)
        RemoveEmptyEdgeParasInTable tbl
        If Not IsBorderlessLayoutTable(tbl) Then FixBordersCore tbl
        fixedCount = fixedCount + 1
        DoEvents
    Next tbl

    EndFastMode doc
    MsgBoxUni _
        Unesc("\u0110\u00E3 s\u1EEDa xong l\u1ED7i tr\u1ED1ng cu\u1ED1i trang & thi\u1EBFu h\u00E0ng cho ") & fixedCount & Unesc(" b\u1EA3ng!") & vbCrLf & _
        Unesc("D\u1EEF li\u1EC7u c\u00E1c d\u00F2ng d\u00E0i gi\u1EDD s\u1EBD t\u1EF1 ch\u1EA3y k\u00EDn cu\u1ED1i trang 1 r\u1ED3i n\u1ED1i ti\u1EBFp sang \u0111\u1EA7u trang 2 k\u00E8m l\u1EB7p l\u1EA1i ti\u00EAu \u0111\u1EC1 v\u00E0 vi\u1EC1n \u0111\u1EA7y \u0111\u1EE7."), _
        MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi x\u1EED l\u00FD ch\u1EA3y \u0111\u1EC1u trang: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_FitPageWidth()
    Dim doc As Document
    Dim tablesToFix As Collection
    Dim tbl As Table
    Dim fixedCount As Long

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    Set tablesToFix = ResolveTargetTables(doc, Unesc("Fix Thi\u1EBFu C\u1ED9t (V\u1EEBa Kh\u1ED5 Gi\u1EA5y)"))
    If tablesToFix Is Nothing Then Exit Sub
    If tablesToFix.Count = 0 Then Exit Sub

    BeginFastMode doc, "RinWord Fix - Vua Kho Giay"
    On Error GoTo ErrHandler

    fixedCount = 0
    For Each tbl In tablesToFix
        FixFitWidthCore tbl
        fixedCount = fixedCount + 1
        DoEvents
    Next tbl

    EndFastMode doc
    MsgBoxUni _
        Unesc("\u0110\u00E3 kh\u00F3a v\u1EEBa kh\u00EDt 100% b\u1EC1 ngang kh\u1ED5 gi\u1EA5y (h\u1EBFt tr\u00E0n l\u1EC1 / thi\u1EBFu c\u1ED9t) cho ") & fixedCount & Unesc(" b\u1EA3ng!"), _
        MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi ch\u1EC9nh b\u1EC1 r\u1ED9ng b\u1EA3ng: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_RepeatHeader()
    Dim doc As Document
    Dim tbl As Table
    Dim c As Cell
    Dim p As Paragraph
    Dim maxSelRow As Long

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    If Not Selection.Information(WD_WITH_IN_TABLE) Or Selection.Tables.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng \u0111\u1EB7t con tr\u1ECF (ho\u1EB7c b\u00F4i \u0111en) d\u00F2ng ti\u00EAu \u0111\u1EC1 \u0111\u1EA7u b\u1EA3ng c\u1EA7n l\u1EB7p l\u1EA1i qua c\u00E1c trang, r\u1ED3i b\u1EA5m l\u1EA1i n\u00FAt n\u00E0y!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Exit Sub
    End If

    Set tbl = Selection.Tables(1)
    maxSelRow = 1
    On Error Resume Next
    For Each c In Selection.Cells
        If c.RowIndex > maxSelRow Then maxSelRow = c.RowIndex
    Next c
    On Error GoTo 0

    If maxSelRow > 5 Then
        MsgBoxUni Unesc("D\u00F2ng ti\u00EAu \u0111\u1EC1 l\u1EB7p l\u1EA1i trong Word b\u1EAFt bu\u1ED9c ph\u1EA3i n\u1EB1m li\u00EAn ti\u1EBFp t\u1EEB H\u00E0ng 1 \u0111\u1EA7u b\u1EA3ng (b\u1EA1n \u0111ang ch\u1ECDn t\u1EDBi H\u00E0ng ") & maxSelRow & Unesc("). H\u00E3y \u0111\u1EB7t con tr\u1ECF \u1EDF H\u00E0ng 1 ho\u1EB7c b\u00F4i \u0111en t\u1EEB H\u00E0ng 1 xu\u1ED1ng d\u00F2ng cu\u1ED1i c\u1EE7a ti\u00EAu \u0111\u1EC1!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Exit Sub
    End If

    BeginFastMode doc, "RinWord Fix - Lap Tieu De Bang"
    On Error GoTo ErrHandler

    ApplyHeaderRowSettings tbl, maxSelRow
    On Error Resume Next
    For Each c In tbl.Range.Cells
        If c.RowIndex <= maxSelRow Then
            For Each p In c.Range.Paragraphs
                p.KeepWithNext = True
            Next p
        End If
    Next c
    On Error GoTo 0

    EndFastMode doc
    MsgBoxUni Unesc("\u0110\u00E3 b\u1EADt t\u1EF1 \u0111\u1ED9ng l\u1EB7p ") & maxSelRow & Unesc(" d\u00F2ng ti\u00EAu \u0111\u1EC1 \u0111\u1EA7u b\u1EA3ng \u1EDF \u0111\u1EA7u m\u1ECDi trang in ti\u1EBFp theo!"), _
              MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi thi\u1EBFt l\u1EADp l\u1EB7p ti\u00EAu \u0111\u1EC1 b\u1EA3ng: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_CenterCells()
    Dim doc As Document
    Dim c As Cell
    Dim p As Paragraph

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    If Not Selection.Information(WD_WITH_IN_TABLE) Then
        MsgBoxUni Unesc("Vui l\u00F2ng \u0111\u1EB7t con tr\u1ECF ho\u1EB7c b\u00F4i \u0111en v\u00F9ng \u00F4 trong b\u1EA3ng tr\u01B0\u1EDBc khi b\u1EA5m C\u0103n Gi\u1EEFa \u00D4!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Exit Sub
    End If

    BeginFastMode doc, "RinWord Fix - Can Giua O"
    On Error GoTo ErrHandler

    For Each c In Selection.Cells
        c.VerticalAlignment = WD_VALIGN_CENTER
        For Each p In c.Range.Paragraphs
            p.Alignment = WD_ALIGN_CENTER
            p.FirstLineIndent = 0
            p.LeftIndent = 0
            p.RightIndent = 0
        Next p
    Next c

    EndFastMode doc
    MsgBoxUni Unesc("\u0110\u00E3 c\u0103n ch\u1EEF n\u1EB1m ngay ch\u00EDnh gi\u1EEFa \u00F4 (ngang + d\u1ECDc) cho v\u00F9ng \u0111\u00E3 ch\u1ECDn!"), _
              MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi c\u0103n gi\u1EEFa \u00F4: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_JustifyCells()
    Dim doc As Document
    Dim c As Cell
    Dim p As Paragraph

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    If Not Selection.Information(WD_WITH_IN_TABLE) Then
        MsgBoxUni Unesc("Vui l\u00F2ng \u0111\u1EB7t con tr\u1ECF ho\u1EB7c b\u00F4i \u0111en v\u00F9ng \u00F4 trong b\u1EA3ng tr\u01B0\u1EDBc khi b\u1EA5m D\u00E0n Ch\u1EEF \u0110\u1EC1u!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Exit Sub
    End If

    BeginFastMode doc, "RinWord Fix - Dan Chu Deu O"
    On Error GoTo ErrHandler

    For Each c In Selection.Cells
        c.VerticalAlignment = WD_VALIGN_TOP
        For Each p In c.Range.Paragraphs
            p.Alignment = WD_ALIGN_JUSTIFY
            p.SpaceBefore = 2
            p.SpaceAfter = 2
            p.LineSpacingRule = WD_LINESPACE_SINGLE
        Next p
    Next c

    EndFastMode doc
    MsgBoxUni Unesc("\u0110\u00E3 d\u00E0n ch\u1EEF \u0111\u1EC1u 2 bi\u00EAn (Justify) v\u00E0 chu\u1EA9n h\u00F3a kho\u1EA3ng c\u00E1ch d\u00F2ng cho v\u00F9ng \u00F4 \u0111\u00E3 ch\u1ECDn!"), _
              MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi d\u00E0n ch\u1EEF \u0111\u1EC1u: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_CleanCellSpacing()
    Dim doc As Document
    Dim tablesToFix As Collection
    Dim tbl As Table
    Dim fixedCount As Long

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    Set tablesToFix = ResolveTargetTables(doc, Unesc("D\u1ECDn Kho\u1EA3ng Tr\u1EAFng, G\u1EA1ch \u0110\u1EA7u D\u00F2ng K\u00E9p & D\u00F2ng Tr\u1ED1ng"))
    If tablesToFix Is Nothing Then Exit Sub
    If tablesToFix.Count = 0 Then Exit Sub

    BeginFastMode doc, "RinWord Fix - Don Loi Khoang Trang"
    On Error GoTo ErrHandler

    fixedCount = 0
    For Each tbl In tablesToFix
        CleanCellSpacingCore tbl, True
        fixedCount = fixedCount + 1
        DoEvents
    Next tbl

    EndFastMode doc
    MsgBoxUni _
        Unesc("\u0110\u00E3 d\u1ECDn s\u1EA1ch d\u00F2ng tr\u1ED1ng \u0111\u1EA7u/cu\u1ED1i \u00F4, l\u1ED7i g\u1EA1ch \u0111\u1EA7u d\u00F2ng k\u00E9p (-   -), d\u1EA5u c\u00E1ch th\u1EEBa v\u00E0 chu\u1EA9n h\u00F3a l\u1EC1 \u00F4 cho ") & fixedCount & Unesc(" b\u1EA3ng (gi\u1EEF nguy\u00EAn 100% ch\u1EEF in \u0111\u1EADm/nghi\u00EAng)!"), _
        MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi d\u1ECDn kho\u1EA3ng tr\u1EAFng: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_DistributeColumns()
    Dim doc As Document
    Dim tbl As Table

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    If Not Selection.Information(WD_WITH_IN_TABLE) Or Selection.Tables.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng \u0111\u1EB7t con tr\u1ECF v\u00E0o b\u00EAn trong b\u1EA3ng c\u1EA7n chia \u0111\u1EC1u \u0111\u1ED9 r\u1ED9ng c\u00E1c c\u1ED9t!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Exit Sub
    End If

    Set tbl = Selection.Tables(1)

    BeginFastMode doc, "RinWord Fix - Chia Deu Cot"
    On Error GoTo ErrHandler

    FixFitWidthCore tbl
    On Error Resume Next
    tbl.Columns.DistributeWidth
    On Error GoTo ErrHandler

    EndFastMode doc
    MsgBoxUni Unesc("\u0110\u00E3 chia \u0111\u1EC1u \u0111\u1ED9 r\u1ED9ng c\u00E1c c\u1ED9t v\u1EEBa kh\u00EDt trang gi\u1EA5y cho b\u1EA3ng hi\u1EC7n t\u1EA1i!"), _
              MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("B\u1EA3ng hi\u1EC7n t\u1EA1i c\u00F3 \u00F4 g\u1ED9p ph\u1EE9c t\u1EA1p kh\u00F4ng th\u1EC3 chia b\u1EB1ng nhau tuy\u1EC7t \u0111\u1ED1i, nh\u01B0ng \u0111\u00E3 \u0111\u01B0\u1EE3c c\u0103n v\u1EEBa kh\u00EDt 100% kh\u1ED5 gi\u1EA5y!"), _
              MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_FullBorders()
    Dim doc As Document
    Dim tablesToFix As Collection
    Dim tbl As Table
    Dim fixedCount As Long

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    Set tablesToFix = ResolveTargetTables(doc, Unesc("K\u1EBB \u0110\u1EE7 Vi\u1EC1n B\u1EA3ng"))
    If tablesToFix Is Nothing Then Exit Sub
    If tablesToFix.Count = 0 Then Exit Sub

    BeginFastMode doc, "RinWord Fix - Ke Du Vien Bang"
    On Error GoTo ErrHandler

    fixedCount = 0
    For Each tbl In tablesToFix
        FixBordersCore tbl
        fixedCount = fixedCount + 1
        DoEvents
    Next tbl

    EndFastMode doc
    MsgBoxUni Unesc("\u0110\u00E3 k\u1EBB \u0111\u1EE7 vi\u1EC1n ngo\u00E0i v\u00E0 l\u01B0\u1EDBi trong (0.5pt) cho ") & fixedCount & Unesc(" b\u1EA3ng!"), _
              MB_OK + MB_ICONINFORMATION, "RinWord Fix"
    Exit Sub

ErrHandler:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi k\u1EBB vi\u1EC1n b\u1EA3ng: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinWord Fix"
End Sub

Public Sub WordFix_PrintPreview()
    Dim doc As Document
    Set doc = GetActiveDocSafe(False)
    If doc Is Nothing Then Exit Sub
    On Error Resume Next
    ActiveWindow.View.Type = WD_PRINT_VIEW
    Application.CommandBars.ExecuteMso "PrintPreviewAndPrint"
    On Error GoTo 0
End Sub


Public Sub WordFix_PageNumbers()
    Dim doc As Document
    Dim actionTag As String
    Dim isTop As Boolean
    Dim alignMode As Long
    Dim fmtIdx As Long
    Dim fontSizePt As Double
    Dim hideFirst As Boolean
    Dim allSecs As Boolean
    Dim startAtNum As Long
    Dim secCount As Long

    Set doc = GetActiveDocSafe(True)
    If doc Is Nothing Then Exit Sub

    On Error GoTo ErrForm
    frmWordPageNumbers.Tag = "CANCEL"
    frmWordPageNumbers.Show
    actionTag = CStr(frmWordPageNumbers.Tag)

    If actionTag = "APPLY" Then
        isTop = CBool(frmWordPageNumbers.optPosTop.Value)
        If CBool(frmWordPageNumbers.optAlignLeft.Value) Then
            alignMode = WD_ALIGN_LEFT
        ElseIf CBool(frmWordPageNumbers.optAlignRight.Value) Then
            alignMode = WD_ALIGN_RIGHT
        Else
            alignMode = WD_ALIGN_CENTER
        End If

        fmtIdx = CLng(frmWordPageNumbers.cboFormat.ListIndex)
        If fmtIdx < 0 Then fmtIdx = 0

        Select Case CLng(frmWordPageNumbers.cboFontSize.ListIndex)
            Case 0: fontSizePt = 12#
            Case 2: fontSizePt = 14#
            Case Else: fontSizePt = 13#
        End Select

        hideFirst = CBool(frmWordPageNumbers.chkHideFirst.Value)
        allSecs = CBool(frmWordPageNumbers.chkAllSections.Value)
        startAtNum = ParsePositiveIntSafe(CStr(frmWordPageNumbers.txtStartNum.Text), 1)

        Unload frmWordPageNumbers

        BeginFastMode doc, "RinWord Fix - Danh So Trang"
        On Error GoTo ErrApply
        secCount = ApplyPageNumbersCore(doc, isTop, alignMode, fmtIdx, fontSizePt, hideFirst, allSecs, startAtNum)
        EndFastMode doc

        MsgBoxUni _
            Unesc("\u0110\u00E3 \u0111\u00E1nh s\u1ED1 trang ho\u00E0n ch\u1EC9nh cho ") & secCount & Unesc(" ph\u1EA7n (Section) c\u1EE7a t\u00E0i li\u1EC7u!") & vbCrLf & vbCrLf & _
            Unesc("\u2022 Ph\u00F4ng ch\u1EEF: Times New Roman, c\u1EE1 ") & CStr(fontSizePt) & "pt." & vbCrLf & _
            Unesc("\u2022 M\u1EB9o: Nh\u1EA5n Ctrl + Z \u0111\u1EC3 ho\u00E0n t\u00E1c ngay n\u1EBFu mu\u1ED1n thay \u0111\u1ED5i ki\u1EC3u \u0111\u00E1nh s\u1ED1."), _
            MB_OK + MB_ICONINFORMATION, Unesc("RinWord Fix - \u0110\u00E1nh S\u1ED1 Trang")
        Exit Sub

    ElseIf actionTag = "CLEAR" Then
        allSecs = CBool(frmWordPageNumbers.chkAllSections.Value)
        Unload frmWordPageNumbers

        BeginFastMode doc, "RinWord Fix - Xoa So Trang"
        On Error GoTo ErrApply
        secCount = ClearPageNumbersCore(doc, allSecs)
        EndFastMode doc

        MsgBoxUni _
            Unesc("\u0110\u00E3 x\u00F3a s\u1EA1ch s\u1ED1 trang \u1EDF \u0111\u1EA7u/ch\u00E2n trang cho ") & secCount & Unesc(" ph\u1EA7n (Section)!"), _
            MB_OK + MB_ICONINFORMATION, Unesc("RinWord Fix - \u0110\u00E1nh S\u1ED1 Trang")
        Exit Sub
    Else
        Unload frmWordPageNumbers
        Exit Sub
    End If

ErrForm:
    On Error Resume Next
    Unload frmWordPageNumbers
    On Error GoTo 0
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 m\u1EDF h\u1ED9p tho\u1EA1i \u0110\u00E1nh s\u1ED1 trang: ") & Err.Description, MB_OK + MB_ICONWARNING, APP_NAME
    Exit Sub

ErrApply:
    EndFastMode doc
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi x\u1EED l\u00FD \u0111\u00E1nh s\u1ED1 trang: ") & Err.Description, MB_OK + MB_ICONWARNING, APP_NAME
End Sub

Public Sub WordFix_CheckUpdate()
    Dim jsonText As String
    Dim latestVer As String
    Dim dlUrl As String
    Dim cmp As Long
    Dim ans As Long
    Dim errMsg As String

    jsonText = HttpGetTextSafe(APP_UPDATE_JSON_URL, errMsg)
    If Len(jsonText) = 0 Then
        jsonText = HttpGetTextSafe(APP_UPDATE_FALLBACK_URL, errMsg)
    End If
    If Len(jsonText) = 0 Then
        ans = MsgBoxUni( _
            Unesc("Kh\u00F4ng th\u1EC3 k\u1EBFt n\u1ED1i m\u00E1y ch\u1EE7 ki\u1EC3m tra c\u1EADp nh\u1EADt l\u00FAc n\u00E0y.") & vbCrLf & _
            Unesc("\u2022 Phi\u00EAn b\u1EA3n hi\u1EC7n t\u1EA1i: ") & APP_NAME & " v" & APP_VERSION & vbCrLf & _
            Unesc("\u2022 Chi ti\u1EBFt: ") & errMsg & vbCrLf & vbCrLf & _
            Unesc("B\u1EA1n c\u00F3 mu\u1ED1n m\u1EDF trang t\u1EA3i ch\u00EDnh th\u1EE9c tr\u00EAn tr\u00ECnh duy\u1EC7t (") & APP_WEBSITE & Unesc(") \u0111\u1EC3 ki\u1EC3m tra th\u1EE7 c\u00F4ng kh\u00F4ng?"), _
            MB_YESNO + MB_ICONWARNING, Unesc("RinWord Fix - Ki\u1EC3m Tra C\u1EADp Nh\u1EADt"))
        If ans = IDYES Then OpenUrlSafe APP_PAGE_URL
        Exit Sub
    End If

    If Not ExtractAppVersionFromJson(jsonText, APP_ID_ON_SITE, latestVer, dlUrl) Then
        jsonText = HttpGetTextSafe(APP_UPDATE_FALLBACK_URL, errMsg)
    End If
    If Not ExtractAppVersionFromJson(jsonText, APP_ID_ON_SITE, latestVer, dlUrl) Then
        ans = MsgBoxUni( _
            Unesc("Phi\u00EAn b\u1EA3n hi\u1EC7n t\u1EA1i: ") & APP_NAME & " v" & APP_VERSION & vbCrLf & _
            Unesc("Ch\u01B0a t\u00ECm th\u1EA5y th\u00F4ng tin b\u1EA3n ph\u00E1t h\u00E0nh m\u1EDBi h\u01A1n tr\u00EAn h\u1EC7 th\u1ED1ng.") & vbCrLf & vbCrLf & _
            Unesc("B\u1EA1n c\u00F3 mu\u1ED1n m\u1EDF trang ch\u1EE7 ") & APP_WEBSITE & Unesc(" \u0111\u1EC3 xem danh s\u00E1ch c\u00F4ng c\u1EE5 m\u1EDBi nh\u1EA5t kh\u00F4ng?"), _
            MB_YESNO + MB_ICONINFORMATION, Unesc("RinWord Fix - Ki\u1EC3m Tra C\u1EADp Nh\u1EADt"))
        If ans = IDYES Then OpenUrlSafe APP_PAGE_URL
        Exit Sub
    End If

    cmp = CompareVersions(latestVer, APP_VERSION)
    If cmp > 0 Then
        ans = MsgBoxUni( _
            Unesc("\u0110\u00C3 C\u00D3 PHI\u00CAN B\u1EA2N M\u1EDAI: ") & APP_NAME & " v" & latestVer & "!" & vbCrLf & _
            Unesc("\u2022 Phi\u00EAn b\u1EA3n \u0111ang c\u00E0i tr\u00EAn m\u00E1y: v") & APP_VERSION & vbCrLf & vbCrLf & _
            Unesc("B\u1EA5m YES \u0111\u1EC3 m\u1EDF trang t\u1EA3i b\u1EA3n m\u1EDBi nh\u1EA5t ngay tr\u00EAn tr\u00ECnh duy\u1EC7t."), _
            MB_YESNO + MB_ICONINFORMATION, Unesc("RinWord Fix - C\u00F3 B\u1EA3n C\u1EADp Nh\u1EADt M\u1EDBi"))
        If ans = IDYES Then
            If Len(dlUrl) > 8 And (Left$(LCase$(dlUrl), 7) = "http://" Or Left$(LCase$(dlUrl), 8) = "https://") Then
                OpenUrlSafe dlUrl
            Else
                OpenUrlSafe APP_PAGE_URL
            End If
        End If
    Else
        MsgBoxUni _
            Unesc("B\u1EA1n \u0111ang s\u1EED d\u1EE5ng phi\u00EAn b\u1EA3n m\u1EDBi nh\u1EA5t!") & vbCrLf & vbCrLf & _
            Unesc("\u2022 Ph\u1EA7n m\u1EC1m: ") & APP_NAME & " v" & APP_VERSION & " (" & APP_RELEASE_DATE & ")" & vbCrLf & _
            Unesc("\u2022 Phi\u00EAn b\u1EA3n tr\u00EAn m\u00E1y ch\u1EE7: v") & latestVer, _
            MB_OK + MB_ICONINFORMATION, Unesc("RinWord Fix - \u0110\u00E3 C\u1EADp Nh\u1EADt M\u1EDBi Nh\u1EA5t")
    End If
End Sub

Public Sub WordFix_About()
    Dim msg As String
    Dim ans As Long

    msg = Unesc("RINWORD FIX v") & APP_VERSION & " (" & APP_RELEASE_DATE & ")" & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Unesc("Add-in Microsoft Word (thu\u1ED9c b\u1ED9 RinFix Office Suite) x\u1EED l\u00FD b\u1EA3ng bi\u1EC3u & \u0111\u00E1nh s\u1ED1 trang chu\u1EA9n v\u0103n b\u1EA3n Vi\u1EC7t Nam.") & vbCrLf & vbCrLf & _
          Unesc("\u2022 B\u1EA3n quy\u1EC1n: Copyright \u00A9 Ti\u1EBFn Ph\u1EA1m") & vbCrLf & _
          Unesc("\u2022 Trang ch\u1EE7: ") & APP_WEBSITE & vbCrLf & _
          Unesc("\u2022 Facebook: ") & APP_FACEBOOK & vbCrLf & vbCrLf & _
          Unesc("T\u00EDnh n\u0103ng n\u1ED5i b\u1EADt:") & vbCrLf & _
          Unesc("  + Fix To\u00E0n B\u1ED9 B\u1EA3ng 1-Click (h\u1EBFt tr\u1ED1ng trang, h\u1EBFt thi\u1EBFu c\u1ED9t/h\u00E0ng, h\u1ED7 tr\u1EE3 \u00F4 g\u1ED9p d\u1ECDc).") & vbCrLf & _
          Unesc("  + B\u1EA3ng \u0110\u00E1nh S\u1ED1 Trang chu\u1EA9n Ngh\u1ECB \u0111\u1ECBnh 30/2020/N\u0110-CP (h\u1ED7 tr\u1EE3 \u1EA9n trang \u0111\u1EA7u).") & vbCrLf & _
          Unesc("  + Ki\u1EC3m tra c\u1EADp nh\u1EADt tr\u1EF1c tuy\u1EBFn & ho\u00E0n t\u00E1c an to\u00E0n b\u1EB1ng 1 b\u01B0\u1EDBc Ctrl + Z.") & vbCrLf & vbCrLf & _
          Unesc("B\u1EA1n c\u00F3 mu\u1ED1n m\u1EDF trang ch\u1EE7 ") & APP_WEBSITE & Unesc(" tr\u00EAn tr\u00ECnh duy\u1EC7t kh\u00F4ng?")

    ans = MsgBoxUni(msg, MB_YESNO + MB_ICONINFORMATION, Unesc("RinWord Fix - Th\u00F4ng Tin B\u1EA3n Quy\u1EC1n"))
    If ans = IDYES Then OpenUrlSafe APP_WEBSITE
End Sub

Public Sub WordFix_ShowHelp()
    Dim msg As String
    msg = Unesc("RINWORD FIX v") & APP_VERSION & Unesc(" - H\u01AF\u1EDANG D\u1EAAN S\u1EEC D\u1EE4NG NHANH") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Unesc("1. Fix To\u00E0n B\u1ED9 B\u1EA3ng (1-Click): H\u1EBFt kho\u1EA3ng tr\u1EAFng cu\u1ED1i trang, h\u1EBFt thi\u1EBFu c\u1ED9t/h\u00E0ng, h\u1ED7 tr\u1EE3 \u00F4 g\u1ED9p d\u1ECDc, l\u1EB7p ti\u00EAu \u0111\u1EC1, c\u0103n ch\u1EEF th\u00F4ng minh, d\u1ECDn g\u1EA1ch k\u00E9p & k\u1EBB \u0111\u1EE7 vi\u1EC1n.") & vbCrLf & _
          Unesc("2. Fix Tr\u1ED1ng Trang / Fix Thi\u1EBFu C\u1ED9t / L\u1EB7p Ti\u00EAu \u0110\u1EC1: S\u1EEDa nhanh t\u1EEBng l\u1ED7i ri\u00EAng l\u1EBB.") & vbCrLf & _
          Unesc("3. \u0110\u00E1nh S\u1ED1 Trang: Ch\u1ECDn \u0110\u1EA7u/Cu\u1ED1i trang, C\u0103n Tr\u00E1i/Gi\u1EEFa/Ph\u1EA3i, 4 ki\u1EC3u \u0111\u1ECBnh d\u1EA1ng, c\u1EE1 ch\u1EEF Times New Roman & \u1EA9n trang 1 chu\u1EA9n N\u011030.") & vbCrLf & _
          Unesc("4. C\u0103n Gi\u1EEFa \u00D4 / D\u00E0n Ch\u1EEF \u0110\u1EC1u / D\u1ECDn Tr\u1ED1ng & G\u1EA1ch K\u00E9p: B\u1EA3o to\u00E0n 100% ch\u1EEF In \u0111\u1EADm/In nghi\u00EAng & gi\u1EEF nguy\u00EAn b\u1EA3ng ch\u1EEF k\u00FD kh\u00F4ng vi\u1EC1n.") & vbCrLf & _
          Unesc("5. C\u1EADp Nh\u1EADt / B\u1EA3n Quy\u1EC1n: Ki\u1EC3m tra b\u1EA3n m\u1EDBi t\u1EEB rinpt95.github.io/app/ & xem th\u00F4ng tin t\u00E1c gi\u1EA3.") & vbCrLf & vbCrLf & _
          Unesc("M\u1EB9o an to\u00E0n: M\u1ECDi thao t\u00E1c \u0111\u1EC1u h\u1ED7 tr\u1EE3 ho\u00E0n t\u00E1c tr\u1ECDn g\u00F3i ch\u1EC9 b\u1EB1ng 1 l\u1EA7n nh\u1EA5n Ctrl + Z.")
    MsgBoxUni msg, MB_OK + MB_ICONINFORMATION, Unesc("RinWord Fix - H\u01B0\u1EDBng D\u1EABn")
End Sub

' ==============================================================================
' PHAN 3: LOI THUAT TOAN XU LY BANG WORD CHUYEN SAU (CORE ENGINE)
' ==============================================================================

' 1. Fix thieu cot / tran le phai (ke ca bang copy tu Excel co o khoa do rong qua kho giay)
Private Sub FixFitWidthCore(ByVal tbl As Table)
    Dim availW As Double
    Dim c As Cell
    Dim rowWidthSum As Double
    Dim maxRowW As Double
    Dim curRowIdx As Long

    On Error Resume Next
    With tbl.Range.Sections(1).PageSetup
        availW = .PageWidth - .LeftMargin - .RightMargin
    End With
    If availW < 100# Then availW = 450#

    ' Tat Text Wrapping (bang troi gay mat hang cuoi trang & khong ngat trang duoc)
    tbl.Rows.WrapAroundText = False
    tbl.Rows.LeftIndent = 0
    tbl.Rows.Alignment = WD_ROW_ALIGN_CENTER

    ' Go khoa o nao co do rong co dinh (Points) qua lon hon kho giay
    maxRowW = 0#
    rowWidthSum = 0#
    curRowIdx = -1
    For Each c In tbl.Range.Cells
        If c.RowIndex <> curRowIdx Then
            If rowWidthSum > maxRowW Then maxRowW = rowWidthSum
            curRowIdx = c.RowIndex
            rowWidthSum = 0#
        End If
        rowWidthSum = rowWidthSum + c.Width
        If c.PreferredWidthType = WD_PREF_WIDTH_POINTS And c.PreferredWidth > (availW * 0.92) Then
            c.PreferredWidthType = WD_PREF_WIDTH_AUTO
            c.PreferredWidth = 0
        End If
    Next c
    If rowWidthSum > maxRowW Then maxRowW = rowWidthSum

    ' Neu tong do rong hang vuot qua kho giay -> thu nho ty le tung o theo % de GIU DUNG ty le cot
    If maxRowW > (availW + 4#) Then
        For Each c In tbl.Range.Cells
            If c.Width > 0 And c.Width < 99999# Then
                c.PreferredWidthType = WD_PREF_WIDTH_PERCENT
                c.PreferredWidth = (c.Width / maxRowW) * 100#
            End If
        Next c
    End If

    tbl.AllowAutoFit = True
    tbl.AutoFitBehavior WD_AUTOFIT_WINDOW
    tbl.PreferredWidthType = WD_PREF_WIDTH_PERCENT
    tbl.PreferredWidth = 100

    tbl.TopPadding = 3
    tbl.BottomPadding = 3
    tbl.LeftPadding = 4
    tbl.RightPadding = 4
    tbl.Spacing = 0
    On Error GoTo 0
End Sub

' 2. Fix khoang trang trong cuoi trang & thieu hang (an toan 100% voi bang co O GOP DOC - khong bi Error 5991!)
Private Sub FixFlowAcrossPagesCore(ByVal tbl As Table, ByVal enableRepeatHeader As Boolean)
    Dim headerMaxRow As Long
    Dim c As Cell
    Dim p As Paragraph
    Dim rIdx As Long

    If enableRepeatHeader Then
        headerMaxRow = DetectHeaderMaxRow(tbl)
    Else
        headerMaxRow = 0
    End If

    On Error Resume Next
    tbl.Rows.WrapAroundText = False
    tbl.Rows.HeightRule = WD_ROW_HEIGHT_AUTO
    tbl.Rows.Height = 0
    tbl.Rows.AllowBreakAcrossPages = True

    ' Luon ap dung tren tung o (c.Range.Rows) de hoat dong 100% ca khi bang co o gop doc (tranh Error 5991)
    For Each c In tbl.Range.Cells
        c.Range.Rows.HeightRule = WD_ROW_HEIGHT_AUTO
        c.Range.Rows.Height = 0
        If enableRepeatHeader And c.RowIndex <= headerMaxRow Then
            c.Range.Rows.HeadingFormat = True
            c.Range.Rows.AllowBreakAcrossPages = False
        Else
            c.Range.Rows.HeadingFormat = False
            c.Range.Rows.AllowBreakAcrossPages = True
        End If
    Next c

    ' Go KeepWithNext / KeepTogether / PageBreakBefore tren tat ca hang du lieu
    For Each p In tbl.Range.Paragraphs
        rIdx = GetParagraphRowIndex(p)
        If enableRepeatHeader And rIdx > 0 And rIdx <= headerMaxRow Then
            p.KeepWithNext = True
            p.KeepTogether = True
            p.PageBreakBefore = False
        Else
            p.KeepWithNext = False
            p.KeepTogether = False
            p.PageBreakBefore = False
            p.WidowControl = False
        End If
    Next p
    On Error GoTo 0
End Sub

Private Function DetectHeaderMaxRow(ByVal tbl As Table) As Long
    Dim maxH As Long
    Dim c As Cell
    Dim firstRowObj As Rows

    maxH = 1
    On Error Resume Next
    For Each c In tbl.Range.Cells
        If c.RowIndex > 4 Then Exit For
        If c.Range.Rows.HeadingFormat = True Then
            If c.RowIndex > maxH Then maxH = c.RowIndex
        End If
    Next c

    Set firstRowObj = tbl.Range.Cells(1).Range.Rows
    If Not firstRowObj Is Nothing Then
        If firstRowObj.Count > maxH And firstRowObj.Count <= 3 Then
            maxH = firstRowObj.Count
        End If
    End If
    On Error GoTo 0

    DetectHeaderMaxRow = maxH
End Function

Private Sub ApplyHeaderRowSettings(ByVal tbl As Table, ByVal headerMaxRow As Long)
    Dim c As Cell
    On Error Resume Next
    tbl.Rows.HeadingFormat = False
    For Each c In tbl.Range.Cells
        If c.RowIndex <= headerMaxRow Then
            c.Range.Rows.HeadingFormat = True
            c.Range.Rows.AllowBreakAcrossPages = False
        Else
            c.Range.Rows.HeadingFormat = False
            c.Range.Rows.AllowBreakAcrossPages = True
        End If
    Next c
    On Error GoTo 0
End Sub

' Nhan dien bang bo cuc khong vien (nhu khoi ky ten, tieu ngu) de khong ke vien nham
Private Function IsBorderlessLayoutTable(ByVal tbl As Table) As Boolean
    Dim hasAnyBorder As Boolean
    hasAnyBorder = False
    On Error Resume Next
    If tbl.Borders(WD_BORDER_TOP).LineStyle <> WD_LINE_STYLE_NONE Then hasAnyBorder = True
    If tbl.Borders(WD_BORDER_BOTTOM).LineStyle <> WD_LINE_STYLE_NONE Then hasAnyBorder = True
    If tbl.Borders(WD_BORDER_LEFT).LineStyle <> WD_LINE_STYLE_NONE Then hasAnyBorder = True
    If tbl.Borders(WD_BORDER_RIGHT).LineStyle <> WD_LINE_STYLE_NONE Then hasAnyBorder = True
    If tbl.Borders(WD_BORDER_HORIZ).LineStyle <> WD_LINE_STYLE_NONE Then hasAnyBorder = True
    If tbl.Borders(WD_BORDER_VERT).LineStyle <> WD_LINE_STYLE_NONE Then hasAnyBorder = True
    On Error GoTo 0
    IsBorderlessLayoutTable = Not hasAnyBorder
End Function

' 3. Can chinh chu thong minh (bo qua o chua bang long nhau de khong pha cau truc)
Private Sub SmartAlignTableCore(ByVal tbl As Table)
    Dim headerMaxRow As Long
    Dim c As Cell
    Dim p As Paragraph
    Dim txt As String
    Dim isShort As Boolean

    headerMaxRow = DetectHeaderMaxRow(tbl)

    On Error Resume Next
    For Each c In tbl.Range.Cells
        If c.Tables.Count = 0 Then
            txt = GetCleanCellText(c)

            If c.RowIndex <= headerMaxRow Then
                c.VerticalAlignment = WD_VALIGN_CENTER
                For Each p In c.Range.Paragraphs
                    p.Alignment = WD_ALIGN_CENTER
                    p.FirstLineIndent = 0
                    p.LeftIndent = 0
                    p.RightIndent = 0
                    p.SpaceBefore = 2
                    p.SpaceAfter = 2
                    p.LineSpacingRule = WD_LINESPACE_SINGLE
                Next p
            Else
                isShort = False
                If c.Range.Paragraphs.Count = 1 Then
                    If Len(txt) = 0 Then
                        isShort = True
                    ElseIf c.ColumnIndex = 1 And Len(txt) <= 18 Then
                        isShort = True
                    ElseIf IsNumeric(txt) Then
                        isShort = True
                    ElseIf Len(txt) <= 26 And Left$(txt, 1) <> "-" And Left$(txt, 1) <> "+" Then
                        isShort = True
                    End If
                End If

                If isShort Then
                    c.VerticalAlignment = WD_VALIGN_CENTER
                    For Each p In c.Range.Paragraphs
                        p.Alignment = WD_ALIGN_CENTER
                        p.FirstLineIndent = 0
                        p.LeftIndent = 0
                        p.RightIndent = 0
                        p.SpaceBefore = 2
                        p.SpaceAfter = 2
                        p.LineSpacingRule = WD_LINESPACE_SINGLE
                    Next p
                Else
                    c.VerticalAlignment = WD_VALIGN_TOP
                    For Each p In c.Range.Paragraphs
                        p.Alignment = WD_ALIGN_JUSTIFY
                        p.SpaceBefore = 2
                        p.SpaceAfter = 2
                        p.LineSpacingRule = WD_LINESPACE_SINGLE
                    Next p
                End If
            End If
        End If
    Next c
    On Error GoTo 0
End Sub

' 4. Don sach dong trong dau/cuoi o, gach dau dong kep & dau cach thua (gioi han nghiem ngat trong tung o!)
Private Sub CleanCellSpacingCore(ByVal tbl As Table, ByVal fixDoubleDash As Boolean)
    Dim c As Cell
    Dim p As Paragraph
    Dim pTxt As String
    Dim cellRng As Range
    Dim guard As Long

    RemoveEmptyEdgeParasInTable tbl

    On Error Resume Next
    For Each c In tbl.Range.Cells
        If c.Tables.Count = 0 Then
            If fixDoubleDash Then
                For Each p In c.Range.Paragraphs
                    If p.Range.ListFormat.ListType <> 0 Then
                        StripLeadingDuplicateBullet p
                        If p.LeftIndent > 18 Then p.LeftIndent = 14
                        If p.FirstLineIndent < -18 Then p.FirstLineIndent = -10
                    Else
                        pTxt = GetCleanParaText(p)
                        If Left$(pTxt, 1) = "-" Or Left$(pTxt, 1) = "+" Then
                            FixManualDashSpacing p
                        End If
                    End If
                Next p
            End If

            ' Gom dau cach kep ben trong tung o (loai tru ky tu ket thuc o, khong bao gio tran ra ngoai bang)
            If InStr(c.Range.Text, "  ") > 0 Then
                guard = 0
                Do While guard < 6 And InStr(c.Range.Text, "  ") > 0
                    guard = guard + 1
                    Set cellRng = c.Range.Duplicate
                    If cellRng.End > cellRng.Start Then
                        cellRng.End = cellRng.End - 1
                        With cellRng.Find
                            .ClearFormatting
                            .Replacement.ClearFormatting
                            .Text = "  "
                            .Replacement.Text = " "
                            .Forward = True
                            .Wrap = 0
                            .Format = False
                            .MatchWildcards = False
                            If Not .Execute(Replace:=2) Then Exit Do
                        End With
                    Else
                        Exit Do
                    End If
                Loop
            End If
        End If
    Next c
    On Error GoTo 0
End Sub

Private Sub StripLeadingDuplicateBullet(ByVal p As Paragraph)
    Dim ch As String
    Dim deletedDash As Boolean
    Dim steps As Long

    On Error Resume Next
    deletedDash = False
    steps = 0
    Do While p.Range.Characters.Count > 1 And steps < 12
        steps = steps + 1
        ch = p.Range.Characters(1).Text
        If ch = " " Or ch = vbTab Or ch = ChrW$(160) Then
            p.Range.Characters(1).Delete
        ElseIf (ch = "-" Or ch = ChrW$(8211) Or ch = ChrW$(8212) Or ch = ChrW$(8226)) And Not deletedDash Then
            p.Range.Characters(1).Delete
            deletedDash = True
        Else
            Exit Do
        End If
    Loop
    On Error GoTo 0
End Sub

Private Sub FixManualDashSpacing(ByVal p As Paragraph)
    Dim ch1 As String
    Dim ch2 As String
    Dim ch3 As String
    Dim steps As Long

    On Error Resume Next
    steps = 0
    Do While p.Range.Characters.Count > 2 And steps < 8
        steps = steps + 1
        ch1 = p.Range.Characters(1).Text
        If ch1 = " " Or ch1 = vbTab Or ch1 = ChrW$(160) Then
            p.Range.Characters(1).Delete
        Else
            Exit Do
        End If
    Loop

    If p.Range.Characters.Count > 3 Then
        ch1 = p.Range.Characters(1).Text
        If ch1 = "-" Or ch1 = ChrW$(8211) Then
            steps = 0
            Do While p.Range.Characters.Count > 2 And steps < 12
                steps = steps + 1
                ch2 = p.Range.Characters(2).Text
                If ch2 = vbTab Or ch2 = ChrW$(160) Then
                    p.Range.Characters(2).Text = " "
                ElseIf ch2 = " " Then
                    If p.Range.Characters.Count > 3 Then
                        ch3 = p.Range.Characters(3).Text
                        If ch3 = " " Or ch3 = vbTab Or ch3 = "-" Or ch3 = ChrW$(8211) Then
                            p.Range.Characters(3).Delete
                        Else
                            Exit Do
                        End If
                    Else
                        Exit Do
                    End If
                ElseIf ch2 = "-" Or ch2 = ChrW$(8211) Then
                    p.Range.Characters(2).Delete
                Else
                    Exit Do
                End If
            Loop
        End If
    End If
    On Error GoTo 0
End Sub

' Xoa sach ca dong trong thua O CUOI O va O DAU O (bao ve 100% hinh anh, Shape, Field & bang long nhau!)
Private Sub RemoveEmptyEdgeParasInTable(ByVal tbl As Table)
    Dim c As Cell
    Dim pCount As Long
    Dim p As Paragraph
    Dim prevP As Paragraph
    Dim guard As Long

    On Error Resume Next
    For Each c In tbl.Range.Cells
        If c.Tables.Count = 0 Then
            ' 1. Xoa cac dong trong thua o cuoi o
            guard = 0
            Do While c.Range.Paragraphs.Count > 1 And guard < 25
                guard = guard + 1
                pCount = c.Range.Paragraphs.Count
                Set p = c.Range.Paragraphs(pCount)

                If IsSafeEmptyParagraph(p) Then
                    Set prevP = c.Range.Paragraphs(pCount - 1)
                    If prevP.Range.Characters.Count >= 1 Then
                        prevP.Range.Characters(prevP.Range.Characters.Count).Delete
                    Else
                        Exit Do
                    End If
                Else
                    Exit Do
                End If
            Loop

            ' 2. Xoa cac dong trong thua o dau o (tu doan 1 tro xuong)
            guard = 0
            Do While c.Range.Paragraphs.Count > 1 And guard < 25
                guard = guard + 1
                Set p = c.Range.Paragraphs(1)
                If IsSafeEmptyParagraph(p) Then
                    p.Range.Delete
                Else
                    Exit Do
                End If
            Loop
        End If
    Next c
    On Error GoTo 0
End Sub

Private Function IsSafeEmptyParagraph(ByVal p As Paragraph) As Boolean
    On Error GoTo ErrSafeP
    If p.Range.InlineShapes.Count > 0 Then
        IsSafeEmptyParagraph = False
        Exit Function
    End If
    If p.Range.ShapeRange.Count > 0 Then
        IsSafeEmptyParagraph = False
        Exit Function
    End If
    If p.Range.Fields.Count > 0 Then
        IsSafeEmptyParagraph = False
        Exit Function
    End If
    IsSafeEmptyParagraph = (Len(GetCleanParaText(p)) = 0)
    Exit Function
ErrSafeP:
    IsSafeEmptyParagraph = False
End Function

' 5. Ke du 6 vien bang (ngoai + luoi trong) de dong bi tach qua trang khong mat net ke
Private Sub FixBordersCore(ByVal tbl As Table)
    Dim bIds(1 To 6) As Long
    Dim i As Long

    bIds(1) = WD_BORDER_TOP
    bIds(2) = WD_BORDER_LEFT
    bIds(3) = WD_BORDER_BOTTOM
    bIds(4) = WD_BORDER_RIGHT
    bIds(5) = WD_BORDER_HORIZ
    bIds(6) = WD_BORDER_VERT

    On Error Resume Next
    For i = 1 To 6
        With tbl.Borders(bIds(i))
            .LineStyle = WD_LINE_STYLE_SINGLE
            .LineWidth = WD_LINE_WIDTH_050PT
            .Color = WD_COLOR_AUTO
        End With
    Next i
    On Error GoTo 0
End Sub

' ==============================================================================
' PHAN 4: HAM TIEN ICH AN TOAN & HO TRO UNICODE TIENG VIET CHUAN
' ==============================================================================

Private Function GetActiveDocSafe(ByVal requireEditable As Boolean) As Document
    If Documents.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi s\u1EED d\u1EE5ng RinWord Fix!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Set GetActiveDocSafe = Nothing
        Exit Function
    End If
    If requireEditable And ActiveDocument.ProtectionType <> WD_NO_PROTECTION Then
        MsgBoxUni Unesc("T\u00E0i li\u1EC7u \u0111ang b\u1ECB kh\u00F3a h\u1EA1n ch\u1EBF ch\u1EC9nh s\u1EEDa (Restrict Editing). Vui l\u00F2ng v\u00E0o Review -> Restrict Editing -> Stop Protection tr\u01B0\u1EDBc khi ch\u1EA1y!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Set GetActiveDocSafe = Nothing
        Exit Function
    End If
    Set GetActiveDocSafe = ActiveDocument
End Function

Private Function ResolveTargetTables(ByVal doc As Document, ByVal actionTitle As String) As Collection
    Dim col As New Collection
    Dim tCount As Long
    Dim ans As Long
    Dim t As Table

    tCount = doc.Tables.Count
    If tCount = 0 Then
        MsgBoxUni Unesc("T\u00E0i li\u1EC7u hi\u1EC7n t\u1EA1i kh\u00F4ng c\u00F3 b\u1EA3ng (Table) n\u00E0o \u0111\u1EC3 x\u1EED l\u00FD!"), _
                  MB_OK + MB_ICONWARNING, "RinWord Fix"
        Set ResolveTargetTables = Nothing
        Exit Function
    End If

    If tCount = 1 Then
        col.Add doc.Tables(1)
        Set ResolveTargetTables = col
        Exit Function
    End If

    If Selection.Information(WD_WITH_IN_TABLE) And Selection.Tables.Count >= 1 Then
        ans = MsgBoxUni( _
            actionTitle & vbCrLf & vbCrLf & _
            Unesc("T\u00E0i li\u1EC7u hi\u1EC7n c\u00F3 ") & tCount & Unesc(" b\u1EA3ng. B\u1EA1n mu\u1ED1n \u00E1p d\u1EE5ng cho:") & vbCrLf & _
            Unesc("\u2022 YES: Ch\u1EC9 b\u1EA3ng \u0111ang \u0111\u1EB7t con tr\u1ECF.") & vbCrLf & _
            Unesc("\u2022 NO: To\u00E0n b\u1ED9 ") & tCount & Unesc(" b\u1EA3ng trong t\u00E0i li\u1EC7u.") & vbCrLf & _
            Unesc("\u2022 CANCEL: H\u1EE7y b\u1ECF."), _
            MB_YESNOCANCEL + MB_ICONQUESTION, "RinWord Fix")

        If ans = IDCANCEL Then
            Set ResolveTargetTables = Nothing
            Exit Function
        ElseIf ans = IDYES Then
            col.Add Selection.Tables(1)
        Else
            For Each t In doc.Tables
                col.Add t
            Next t
        End If
    Else
        ans = MsgBoxUni( _
            actionTitle & vbCrLf & vbCrLf & _
            Unesc("Con tr\u1ECF hi\u1EC7n kh\u00F4ng n\u1EB1m trong b\u1EA3ng n\u00E0o. B\u1EA1n c\u00F3 mu\u1ED1n \u00E1p d\u1EE5ng cho TO\u00C0N B\u1ED8 ") & tCount & Unesc(" b\u1EA3ng trong t\u00E0i li\u1EC7u kh\u00F4ng?"), _
            MB_YESNO + MB_ICONQUESTION, "RinWord Fix")

        If ans <> IDYES Then
            Set ResolveTargetTables = Nothing
            Exit Function
        End If
        For Each t In doc.Tables
            col.Add t
        Next t
    End If

    Set ResolveTargetTables = col
End Function

Private Function GetParagraphRowIndex(ByVal p As Paragraph) As Long
    On Error GoTo ErrIdx
    GetParagraphRowIndex = p.Range.Cells(1).RowIndex
    Exit Function
ErrIdx:
    GetParagraphRowIndex = 0
End Function

Private Function GetCleanCellText(ByVal c As Cell) As String
    Dim s As String
    On Error GoTo ErrTxt
    s = c.Range.Text
    s = Replace(s, Chr$(7), "")
    s = Replace(s, Chr$(13), " ")
    s = Replace(s, Chr$(10), " ")
    s = Replace(s, Chr$(11), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    GetCleanCellText = Trim$(s)
    Exit Function
ErrTxt:
    GetCleanCellText = ""
End Function

Private Function GetCleanParaText(ByVal p As Paragraph) As String
    Dim s As String
    On Error GoTo ErrPTxt
    s = p.Range.Text
    s = Replace(s, Chr$(7), "")
    s = Replace(s, Chr$(13), "")
    s = Replace(s, Chr$(10), "")
    s = Replace(s, Chr$(11), "")
    s = Replace(s, vbTab, "")
    s = Replace(s, ChrW$(160), "")
    GetCleanParaText = Trim$(s)
    Exit Function
ErrPTxt:
    GetCleanParaText = ""
End Function

Private Sub BeginFastMode(ByVal doc As Document, ByVal undoTitle As String)
    On Error Resume Next
    If Not mFastModeActive Then
        mPrevScreenUpdating = Application.ScreenUpdating
        mPrevTrackRevisions = doc.TrackRevisions
        mFastModeActive = True
    End If
    doc.TrackRevisions = False
    Application.UndoRecord.StartCustomRecord undoTitle
    Application.ScreenUpdating = False
    On Error GoTo 0
End Sub

Private Sub EndFastMode(ByVal doc As Document)
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    If mFastModeActive Then
        If Not doc Is Nothing Then doc.TrackRevisions = mPrevTrackRevisions
        Application.ScreenUpdating = mPrevScreenUpdating
        mFastModeActive = False
    Else
        Application.ScreenUpdating = True
    End If
    Application.ScreenRefresh
    On Error GoTo 0
End Sub


' ==============================================================================
' PHAN 5: DONG CO DANH SO TRANG WORD, CAP NHAT & TIEN ICH CHONG TYPE MISMATCH
' ==============================================================================

Private Function ApplyPageNumbersCore(ByVal doc As Document, ByVal isTop As Boolean, _
                                      ByVal alignMode As Long, ByVal fmtIdx As Long, _
                                      ByVal fontSizePt As Double, ByVal hideFirstPage As Boolean, _
                                      ByVal allSections As Boolean, ByVal startAtNum As Long) As Long
    Dim sec As Section
    Dim targetSecs As New Collection
    Dim hf As HeaderFooter
    Dim rng As Range
    Dim p As Paragraph
    Dim idx As Long
    Dim curSecIdx As Long

    If allSections Then
        For Each sec In doc.Sections
            targetSecs.Add sec
        Next sec
    Else
        On Error Resume Next
        curSecIdx = Selection.Sections(1).Index
        On Error GoTo 0
        If curSecIdx < 1 Or curSecIdx > doc.Sections.Count Then curSecIdx = 1
        targetSecs.Add doc.Sections(curSecIdx)
    End If

    idx = 0
    For Each sec In targetSecs
        idx = idx + 1
        On Error Resume Next
        If idx = 1 Then
            sec.PageSetup.DifferentFirstPageHeaderFooter = hideFirstPage
        ElseIf Not allSections Then
            sec.PageSetup.DifferentFirstPageHeaderFooter = hideFirstPage
        Else
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
        End If

        If isTop Then
            Set hf = sec.Headers(WD_HEADER_FOOTER_PRIMARY)
        Else
            Set hf = sec.Footers(WD_HEADER_FOOTER_PRIMARY)
        End If

        If idx > 1 And allSections Then
            hf.LinkToPrevious = True
        Else
            If sec.Index > 1 Then hf.LinkToPrevious = False

            ClearHeaderFooterContent hf

            If startAtNum > 1 Then
                hf.PageNumbers.RestartNumberingAtSection = True
                hf.PageNumbers.StartingNumber = startAtNum
            Else
                hf.PageNumbers.RestartNumberingAtSection = False
            End If

            Set rng = hf.Range
            rng.Collapse 1

            Select Case fmtIdx
                Case 1
                    rng.InsertAfter "Trang "
                    rng.Collapse 0
                    rng.Fields.Add Range:=rng, Type:=WD_FIELD_PAGE, PreserveFormatting:=True
                Case 2
                    rng.InsertAfter "Trang "
                    rng.Collapse 0
                    rng.Fields.Add Range:=rng, Type:=WD_FIELD_PAGE, PreserveFormatting:=True
                    Set rng = hf.Range
                    rng.Collapse 0
                    rng.InsertAfter " / "
                    rng.Collapse 0
                    rng.Fields.Add Range:=rng, Type:=WD_FIELD_NUMPAGES, PreserveFormatting:=True
                Case 3
                    rng.InsertAfter "- "
                    rng.Collapse 0
                    rng.Fields.Add Range:=rng, Type:=WD_FIELD_PAGE, PreserveFormatting:=True
                    Set rng = hf.Range
                    rng.Collapse 0
                    rng.InsertAfter " -"
                Case Else
                    rng.Fields.Add Range:=rng, Type:=WD_FIELD_PAGE, PreserveFormatting:=True
            End Select

            With hf.Range
                .Font.Name = "Times New Roman"
                .Font.Size = fontSizePt
                .Font.Bold = False
                .Font.Italic = False
                .Font.Color = WD_COLOR_AUTO
                For Each p In .Paragraphs
                    p.Alignment = alignMode
                    p.SpaceBefore = 0
                    p.SpaceAfter = 0
                    p.FirstLineIndent = 0
                    p.LeftIndent = 0
                    p.RightIndent = 0
                Next p
                .Fields.Update
            End With
        End If
        On Error GoTo 0
    Next sec

    ApplyPageNumbersCore = targetSecs.Count
End Function

Private Function ClearPageNumbersCore(ByVal doc As Document, ByVal allSections As Boolean) As Long
    Dim sec As Section
    Dim targetSecs As New Collection
    Dim curSecIdx As Long

    If allSections Then
        For Each sec In doc.Sections
            targetSecs.Add sec
        Next sec
    Else
        On Error Resume Next
        curSecIdx = Selection.Sections(1).Index
        On Error GoTo 0
        If curSecIdx < 1 Or curSecIdx > doc.Sections.Count Then curSecIdx = 1
        targetSecs.Add doc.Sections(curSecIdx)
    End If

    On Error Resume Next
    For Each sec In targetSecs
        ClearHeaderFooterContent sec.Headers(WD_HEADER_FOOTER_PRIMARY)
        ClearHeaderFooterContent sec.Footers(WD_HEADER_FOOTER_PRIMARY)
    Next sec
    On Error GoTo 0

    ClearPageNumbersCore = targetSecs.Count
End Function

Private Sub ClearHeaderFooterContent(ByVal hf As HeaderFooter)
    Dim i As Long
    On Error Resume Next
    For i = hf.PageNumbers.Count To 1 Step -1
        hf.PageNumbers(i).Delete
    Next i
    For i = hf.Range.Fields.Count To 1 Step -1
        hf.Range.Fields(i).Delete
    Next i
    hf.Range.Text = ""
    On Error GoTo 0
End Sub

Private Function ParsePositiveIntSafe(ByVal s As String, ByVal fallbackVal As Long) As Long
    Dim cleaned As String
    Dim v As Double
    cleaned = Trim$(s)
    If Len(cleaned) = 0 Or Not IsNumeric(cleaned) Then
        ParsePositiveIntSafe = fallbackVal
        Exit Function
    End If
    v = Val(cleaned)
    If v < 1# Or v > 9999# Then
        ParsePositiveIntSafe = fallbackVal
    Else
        ParsePositiveIntSafe = CLng(Int(v))
    End If
End Function

Public Function CompareVersions(ByVal v1 As String, ByVal v2 As String) As Long
    Dim a1() As String
    Dim a2() As String
    Dim i As Long
    Dim n1 As Long, n2 As Long
    Dim s1 As String, s2 As String

    s1 = NormalizeVersionString(v1)
    s2 = NormalizeVersionString(v2)
    If Len(s1) = 0 And Len(s2) = 0 Then
        CompareVersions = 0
        Exit Function
    End If

    a1 = Split(s1, ".")
    a2 = Split(s2, ".")

    For i = 0 To 3
        n1 = 0
        n2 = 0
        If i <= UBound(a1) Then n1 = CLng(Val(a1(i)))
        If i <= UBound(a2) Then n2 = CLng(Val(a2(i)))
        If n1 > n2 Then
            CompareVersions = 1
            Exit Function
        ElseIf n1 < n2 Then
            CompareVersions = -1
            Exit Function
        End If
    Next i
    CompareVersions = 0
End Function

Private Function NormalizeVersionString(ByVal rawVer As String) As String
    Dim i As Long
    Dim ch As String
    Dim res As String
    Dim started As Boolean

    res = ""
    started = False
    For i = 1 To Len(rawVer)
        ch = Mid$(rawVer, i, 1)
        If (ch >= "0" And ch <= "9") Then
            res = res & ch
            started = True
        ElseIf ch = "." And started Then
            res = res & ch
        ElseIf started Then
            Exit For
        End If
    Next i
    NormalizeVersionString = res
End Function

Private Function HttpGetTextSafe(ByVal url As String, ByRef outErr As String) As String
    Dim httpObj As Object
    Dim statusCode As Long

    HttpGetTextSafe = ""
    outErr = ""

    On Error Resume Next
    Set httpObj = CreateObject("WinHttp.WinHttpRequest.5.1")
    If Not httpObj Is Nothing Then
        httpObj.SetTimeouts 4000, 4000, 4000, 6000
        httpObj.Open "GET", url, False
        httpObj.SetRequestHeader "User-Agent", APP_USER_AGENT & "/" & APP_VERSION
        httpObj.SetRequestHeader "Cache-Control", "no-cache"
        httpObj.Send
        If Err.Number = 0 Then
            statusCode = CLng(httpObj.Status)
            If statusCode = 200 Then
                HttpGetTextSafe = CStr(httpObj.ResponseText)
                Exit Function
            Else
                outErr = "HTTP " & CStr(statusCode)
            End If
        Else
            outErr = Err.Description
        End If
    End If

    Err.Clear
    Set httpObj = CreateObject("MSXML2.XMLHTTP")
    If Not httpObj Is Nothing Then
        httpObj.Open "GET", url, False
        httpObj.SetRequestHeader "User-Agent", APP_USER_AGENT & "/" & APP_VERSION
        httpObj.Send
        If Err.Number = 0 Then
            If CLng(httpObj.Status) = 200 Then
                HttpGetTextSafe = CStr(httpObj.ResponseText)
                outErr = ""
                Exit Function
            Else
                outErr = "HTTP " & CStr(httpObj.Status)
            End If
        Else
            If Len(outErr) = 0 Then outErr = Err.Description
        End If
    End If
    On Error GoTo 0
End Function

Public Function ExtractAppVersionFromJson(ByVal jsonText As String, ByVal appId As String, _
                                          ByRef outVersion As String, ByRef outDownloadUrl As String) As Boolean
    Dim posId As Long
    Dim posNextId As Long
    Dim blockTxt As String

    outVersion = ""
    outDownloadUrl = ""
    ExtractAppVersionFromJson = False

    If Len(jsonText) = 0 Then Exit Function

    posId = InStr(1, jsonText, """" & appId & """", vbTextCompare)
    If posId <= 0 Then
        outVersion = ExtractJsonStringField(jsonText, "tag_name")
        outDownloadUrl = ExtractJsonStringField(jsonText, "html_url")
        If Len(NormalizeVersionString(outVersion)) > 0 Then
            outVersion = NormalizeVersionString(outVersion)
            ExtractAppVersionFromJson = True
        End If
        Exit Function
    End If

    posNextId = InStr(posId + Len(appId) + 2, jsonText, """id""", vbTextCompare)
    If posNextId > posId Then
        blockTxt = Mid$(jsonText, posId, posNextId - posId)
    Else
        blockTxt = Mid$(jsonText, posId, 2500)
    End If

    outVersion = NormalizeVersionString(ExtractJsonStringField(blockTxt, "version"))
    outDownloadUrl = ExtractJsonStringField(blockTxt, "downloadUrl")
    If Len(outVersion) > 0 Then
        ExtractAppVersionFromJson = True
    End If
End Function

Private Function ExtractJsonStringField(ByVal blockTxt As String, ByVal fieldName As String) As String
    Dim pat As String
    Dim posKey As Long
    Dim posColon As Long
    Dim posQ1 As Long
    Dim posQ2 As Long

    ExtractJsonStringField = ""
    pat = """" & fieldName & """"
    posKey = InStr(1, blockTxt, pat, vbTextCompare)
    If posKey <= 0 Then Exit Function

    posColon = InStr(posKey + Len(pat), blockTxt, ":")
    If posColon <= 0 Then Exit Function

    posQ1 = InStr(posColon + 1, blockTxt, """")
    If posQ1 <= 0 Then Exit Function

    posQ2 = InStr(posQ1 + 1, blockTxt, """")
    If posQ2 <= posQ1 Then Exit Function

    ExtractJsonStringField = Mid$(blockTxt, posQ1 + 1, posQ2 - posQ1 - 1)
End Function

Private Sub OpenUrlSafe(ByVal url As String)
    Dim sh As Object
    On Error Resume Next
    If Left$(LCase$(url), 8) <> "https://" And Left$(LCase$(url), 7) <> "http://" Then Exit Sub
    Set sh = CreateObject("WScript.Shell")
    If Not sh Is Nothing Then
        sh.Run """" & url & """", 1, False
    End If
    On Error GoTo 0
End Sub

Private Function IsValidHex4(ByVal s As String) As Boolean
    Dim i As Long
    Dim ch As String
    If Len(s) <> 4 Then
        IsValidHex4 = False
        Exit Function
    End If
    For i = 1 To 4
        ch = UCase$(Mid$(s, i, 1))
        If Not ((ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "F")) Then
            IsValidHex4 = False
            Exit Function
        End If
    Next i
    IsValidHex4 = True
End Function

Public Function Unesc(ByVal s As String) As String
    Dim i As Long, n As Long
    Dim res As String
    Dim ch As String, nxt As String, hexCode As String

    n = Len(s)
    i = 1
    res = ""

    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = "\" And i < n Then
            nxt = Mid$(s, i + 1, 1)
            If nxt = "u" And i + 5 <= n Then
                hexCode = Mid$(s, i + 2, 4)
                If IsValidHex4(hexCode) Then
                    res = res & ChrW$(CLng("&H" & hexCode))
                    i = i + 6
                Else
                    res = res & ch
                    i = i + 1
                End If
            ElseIf nxt = "n" Then
                res = res & vbCrLf
                i = i + 2
            ElseIf nxt = "\" Then
                res = res & "\"
                i = i + 2
            Else
                res = res & ch
                i = i + 1
            End If
        Else
            res = res & ch
            i = i + 1
        End If
    Loop

    Unesc = res
End Function

Public Function MsgBoxUni(ByVal prompt As String, _
                          Optional ByVal buttons As Long = 0, _
                          Optional ByVal title As String = "RinWord Fix") As Long
    On Error GoTo FallbackMsg
    MsgBoxUni = MessageBoxW(GetActiveWindow(), StrPtr(prompt), StrPtr(title), buttons)
    Exit Function
FallbackMsg:
    MsgBoxUni = MsgBox(prompt, buttons, title)
End Function

