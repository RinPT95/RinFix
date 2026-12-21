Attribute VB_Name = "modRinExcelFix"
Option Explicit

' ==============================================================================
' RinExcel Fix v3.1.1 (RinFix Office Suite) - Excel Add-in Can Le, Dan Trang & So Trang
'   - [LOCKED & SIGNED] Toan bo 9 chuc nang can o, o gop, tach dong tran trang v1.1.0
'   - [v2.0.0] Hop thoai frmExcelPageNumbers (0 loi Error 438, 0 loi Type Mismatch,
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

Public Const APP_NAME As String = "RinExcel Fix"
Public Const APP_USER_AGENT As String = "RinExcelFix"
Public Const APP_VERSION As String = "3.1.1"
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

Private Const MENU_TAG As String = "RinExcelFix_ClassicMenu_v200"
Private Const MSO_CONTROL_POPUP As Long = 10
Private Const MSO_CONTROL_BUTTON As Long = 1
Private Const ROW_PADDING_PT As Double = 5#
Private Const MAX_EXCEL_ROW_HEIGHT As Double = 408#
Private Const MIN_SPLIT_SPACE_PT As Double = 22#
Private Const MAX_EXTRA_PAD_PER_ROW As Double = 8#
Private Const XL_AUTOMATIC_VAL As Long = -4105

Public gRibbon As IRibbonUI
Public gRibbonLoaded As Boolean

Private mPrevCalc As XlCalculation
Private mPrevScreen As Boolean
Private mPrevEvents As Boolean
Private mFastModeActive As Boolean

' ==============================================================================
' PHAN 1: KHOI TAO ADD-IN, RIBBON CALLBACKS & MENU DU PHONG
' ==============================================================================

Public Sub Auto_Open()
    On Error Resume Next
    Application.OnKey "^+F", "'" & ThisWorkbook.Name & "'!Fix_AllInOne"
    If Not gRibbonLoaded Then
        CreateClassicAddInsMenu
    End If
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    StopAutoSaveTimer
    Application.OnKey "^+F"
    DeleteClassicAddInsMenu
End Sub

Public Sub Ribbon_OnLoad(ribbon As IRibbonUI)
    On Error Resume Next
    Set gRibbon = ribbon
    gRibbonLoaded = True
    DeleteClassicAddInsMenu
End Sub

Public Sub Ribbon_CenterCell(control As IRibbonControl)
    Fix_CenterCell
End Sub

Public Sub Ribbon_JustifyCell(control As IRibbonControl)
    Fix_JustifyCell
End Sub

Public Sub Ribbon_SmartAutoFit(control As IRibbonControl)
    Fix_SmartAutoFit
End Sub

Public Sub Ribbon_FitOnePageWide(control As IRibbonControl)
    Fix_FitOnePageWide
End Sub

Public Sub Ribbon_SplitOverflowRows(control As IRibbonControl)
    Fix_SplitOverflowRows
End Sub

Public Sub Ribbon_BalancePages(control As IRibbonControl)
    Fix_BalancePagesOnly
End Sub

Public Sub Ribbon_AllInOne(control As IRibbonControl)
    Fix_AllInOne
End Sub

Public Sub Ribbon_PageNumbers(control As IRibbonControl)
    Fix_PageNumbers
End Sub

Public Sub Ribbon_ResetLayout(control As IRibbonControl)
    Fix_ResetLayout
End Sub

Public Sub Ribbon_PrintPreview(control As IRibbonControl)
    Fix_PrintPreview
End Sub

Public Sub Ribbon_CheckUpdate(control As IRibbonControl)
    Fix_CheckUpdate
End Sub

Public Sub Ribbon_About(control As IRibbonControl)
    Fix_About
End Sub

Public Sub Ribbon_ShowHelp(control As IRibbonControl)
    Fix_ShowHelp
End Sub

Private Sub CreateClassicAddInsMenu()
    On Error Resume Next
    DeleteClassicAddInsMenu

    Dim cb As Object
    Dim pop As Object
    Set cb = Application.CommandBars("Worksheet Menu Bar")
    If cb Is Nothing Then Exit Sub

    Set pop = cb.Controls.Add(Type:=MSO_CONTROL_POPUP, Temporary:=True)
    pop.Caption = "RinExcel Fix"
    pop.Tag = MENU_TAG

    AddMenuItem pop, Unesc("1. Fix To\u00E0n B\u1ED9 (1-Click T\u1EA5t C\u1EA3)"), "Fix_AllInOne", 59
    AddMenuItem pop, Unesc("2. C\u0103n Ch\u1EEF Ch\u00EDnh Gi\u1EEFa \u00D4"), "Fix_CenterCell", 122
    AddMenuItem pop, Unesc("3. D\u00E0n Ch\u1EEF \u0110\u1EC1u Trong \u00D4 (Justify)"), "Fix_JustifyCell", 124
    AddMenuItem pop, Unesc("4. T\u1EF1 Kh\u1EDBp Chi\u1EC1u Cao (K\u1EC3 C\u1EA3 \u00D4 G\u1ED9p)"), "Fix_SmartAutoFit", 542
    AddMenuItem pop, Unesc("5. Fix Nh\u1EA3y C\u1ED9t (V\u1EEBa 1 Trang Ngang)"), "Fix_FitOnePageWide", 247
    AddMenuItem pop, Unesc("6. Fix Tr\u1ED1ng Trang & T\u00E1ch D\u00F2ng Tr\u00E0n Trang"), "Fix_SplitOverflowRows", 500
    AddMenuItem pop, Unesc("7. D\u00E0n \u0110\u1EC1u Kho\u1EA3ng Tr\u1ED1ng T\u1EEBng Trang"), "Fix_BalancePagesOnly", 109
    AddMenuItem pop, Unesc("8. \u0110\u00E1nh S\u1ED1 Trang In (Chu\u1EA9n N\u011030)"), "Fix_PageNumbers", 252
    AddMenuItem pop, Unesc("9. Xem Tr\u01B0\u1EDBc Khi In"), "Fix_PrintPreview", 109
    AddMenuItem pop, Unesc("10. Kh\u00F4i Ph\u1EE5c Ng\u1EAFt Trang M\u1EB7c \u0110\u1ECBnh"), "Fix_ResetLayout", 128
    AddMenuItem pop, Unesc("11. Ki\u1EC3m Tra C\u1EADp Nh\u1EADt"), "Fix_CheckUpdate", 459
    AddMenuItem pop, Unesc("12. Th\u00F4ng Tin B\u1EA3n Quy\u1EC1n"), "Fix_About", 487
    AddMenuItem pop, Unesc("13. H\u01B0\u1EDBng D\u1EABn S\u1EED D\u1EE5ng"), "Fix_ShowHelp", 984
End Sub

Private Sub AddMenuItem(pop As Object, ByVal cap As String, ByVal act As String, ByVal faceId As Long)
    On Error Resume Next
    Dim btn As Object
    Set btn = pop.Controls.Add(Type:=MSO_CONTROL_BUTTON, Temporary:=True)
    btn.Caption = cap
    btn.OnAction = "'" & ThisWorkbook.Name & "'!" & act
    btn.FaceId = faceId
End Sub

Private Sub DeleteClassicAddInsMenu()
    On Error Resume Next
    Dim cb As Object
    Dim ctrl As Object
    Set cb = Application.CommandBars("Worksheet Menu Bar")
    If cb Is Nothing Then Exit Sub
    For Each ctrl In cb.Controls
        If ctrl.Tag = MENU_TAG Then ctrl.Delete
    Next ctrl
End Sub

' ==============================================================================
' PHAN 2: CAC CHUC NANG CHINH - [LOCKED & SIGNED v1.1.0] + [v2.0.0]
' ==============================================================================

Public Sub Fix_CenterCell()
    Dim ws As Worksheet
    Dim rng As Range
    Set ws = GetActiveWorksheetSafe(True, False)
    If ws Is Nothing Then Exit Sub

    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    BeginFastMode
    On Error GoTo ErrHandler

    With rng
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    SmartAutoFitRange ws, rng, ROW_PADDING_PT

    EndFastMode
    MsgBoxUni Unesc("\u0110\u00E3 c\u0103n ch\u1EEF n\u1EB1m ch\u00EDnh gi\u1EEFa \u00F4 v\u00E0 t\u1EF1 kh\u1EDBp chi\u1EC1u cao cho v\u00F9ng \u0111\u00E3 ch\u1ECDn!"), _
              MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
    Exit Sub
ErrHandler:
    CleanupTempSheet ws.Parent
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi c\u0103n gi\u1EEFa \u00F4: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_JustifyCell()
    Dim ws As Worksheet
    Dim rng As Range
    Set ws = GetActiveWorksheetSafe(True, False)
    If ws Is Nothing Then Exit Sub

    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    BeginFastMode
    On Error GoTo ErrHandler

    With rng
        .WrapText = True
        .HorizontalAlignment = xlJustify
        .VerticalAlignment = xlCenter
    End With

    SmartAutoFitRange ws, rng, ROW_PADDING_PT

    EndFastMode
    MsgBoxUni Unesc("\u0110\u00E3 d\u00E0n ch\u1EEF \u0111\u1EC1u 2 bi\u00EAn trong \u00F4 (c\u0103n gi\u1EEFa theo chi\u1EC1u d\u1ECDc) v\u00E0 t\u1EF1 kh\u1EDBp chi\u1EC1u cao!"), _
              MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
    Exit Sub
ErrHandler:
    CleanupTempSheet ws.Parent
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi d\u00E0n ch\u1EEF \u0111\u1EC1u: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_SmartAutoFit()
    Dim ws As Worksheet
    Dim rng As Range
    Set ws = GetActiveWorksheetSafe(True, False)
    If ws Is Nothing Then Exit Sub

    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    BeginFastMode
    On Error GoTo ErrHandler

    rng.WrapText = True
    SmartAutoFitRange ws, rng, ROW_PADDING_PT

    EndFastMode
    MsgBoxUni Unesc("\u0110\u00E3 t\u1EF1 \u0111\u1ED9ng kh\u1EDBp chi\u1EC1u cao to\u00E0n b\u1ED9 d\u00F2ng (h\u1ED7 tr\u1EE3 c\u1EA3 \u00F4 g\u1ED9p & ch\u1EEF \u0111\u1ECBnh d\u1EA1ng h\u1ED7n h\u1EE3p, ch\u1ED1ng m\u1EA5t d\u1EA5u Ti\u1EBFng Vi\u1EC7t)!"), _
              MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
    Exit Sub
ErrHandler:
    CleanupTempSheet ws.Parent
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi kh\u1EDBp chi\u1EC1u cao d\u00F2ng: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_FitOnePageWide()
    Dim ws As Worksheet
    Set ws = GetActiveWorksheetSafe(True, False)
    If ws Is Nothing Then Exit Sub

    BeginFastMode
    On Error GoTo ErrHandler

    ApplyFitOnePageWideCore ws

    EndFastMode
    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 s\u1EEDa l\u1ED7i nh\u1EA3y c\u1ED9t sang trang kh\u00E1c! To\u00E0n b\u1ED9 c\u1ED9t \u0111\u00E3 v\u1EEBa kh\u00EDt 1 trang ngang v\u00E0 c\u0103n gi\u1EEFa trang gi\u1EA5y."), _
              MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
    Exit Sub
ErrHandler:
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi thi\u1EBFt l\u1EADp trang in: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_SplitOverflowRows()
    Dim srcWs As Worksheet
    Dim ws As Worksheet
    Dim ans As Long
    Dim splitCount As Long
    Dim balancedPages As Long
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    Dim totalPages As Long

    Set srcWs = GetActiveWorksheetSafe(False, False)
    If srcWs Is Nothing Then Exit Sub

    ans = MsgBoxUni( _
        Unesc("T\u00EDnh n\u0103ng n\u00E0y s\u1EBD t\u1EF1 \u0111\u1ED9ng t\u00E1ch c\u00E1c d\u00F2ng qu\u00E1 d\u00E0i b\u1ECB \u0111\u1EA9y sang trang sau (\u0111\u1EC3 trang tr\u01B0\u1EDBc hi\u1EC3n th\u1ECB \u0111\u1EE7 n\u1ED9i dung, ph\u1EA7n thi\u1EBFu t\u1EF1 nh\u1EA3y ti\u1EBFp sang trang k\u1EBF) v\u00E0 d\u00E0n \u0111\u1EC1u kho\u1EA3ng tr\u1ED1ng m\u1ECDi trang.") & vbCrLf & vbCrLf & _
        Unesc("B\u1EA1n c\u00F3 mu\u1ED1n t\u1EA1o m\u1ED9t B\u1EA2N SAO SHEET M\u1EDAI (\u0111u\u00F4i _InAn) \u0111\u1EC3 gi\u1EEF nguy\u00EAn 100% d\u1EEF li\u1EC7u & c\u00F4ng th\u1EE9c g\u1ED1c kh\u00F4ng?") & vbCrLf & _
        Unesc("\u2022 Ch\u1ECDn YES (Khuy\u00EAn d\u00F9ng): X\u1EED l\u00FD tr\u00EAn sheet b\u1EA3n sao _InAn.") & vbCrLf & _
        Unesc("\u2022 Ch\u1ECDn NO: X\u1EED l\u00FD tr\u1EF1c ti\u1EBFp tr\u00EAn sheet hi\u1EC7n t\u1EA1i.") & vbCrLf & _
        Unesc("\u2022 Ch\u1ECDn CANCEL: H\u1EE7y b\u1ECF."), _
        MB_YESNOCANCEL + MB_ICONQUESTION, Unesc("RinExcel Fix - T\u00E1ch D\u00F2ng Tr\u00E0n Trang"))

    If ans = IDCANCEL Then Exit Sub

    If ans = IDYES Then
        If srcWs.Parent.ProtectStructure Then
            MsgBoxUni Unesc("Workbook \u0111ang b\u1ECB kh\u00F3a c\u1EA5u tr\u00FAc (Protect Workbook Structure) n\u00EAn kh\u00F4ng th\u1EC3 t\u1EA1o sheet b\u1EA3n sao. H\u00E3y m\u1EDF kh\u00F3a c\u1EA5u tr\u00FAc ho\u1EB7c ch\u1ECDn NO!"), _
                      MB_OK + MB_ICONWARNING, "RinExcel Fix"
            Exit Sub
        End If
    Else
        If srcWs.ProtectContents Then
            MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet). Vui l\u00F2ng v\u00E0o Review -> Unprotect Sheet tr\u01B0\u1EDBc khi ch\u1EA1y!"), _
                      MB_OK + MB_ICONWARNING, "RinExcel Fix"
            Exit Sub
        End If
    End If

    BeginFastMode
    On Error GoTo ErrHandler

    If ans = IDYES Then
        Set ws = CreatePrintCopySheet(srcWs)
        If ws.ProtectContents Then
            EndFastMode
            MsgBoxUni Unesc("Sheet b\u1EA3n sao v\u1EABn \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet). Vui l\u00F2ng m\u1EDF kh\u00F3a \u1EDF sheet g\u1ED1c tr\u01B0\u1EDBc khi ch\u1EA1y!"), _
                      MB_OK + MB_ICONWARNING, "RinExcel Fix"
            Exit Sub
        End If
    Else
        Set ws = srcWs
    End If

    ws.Activate

    If Not GetRealUsedBounds(ws, fRow, lRow, fCol, lCol) Then
        EndFastMode
        MsgBoxUni Unesc("Trang t\u00EDnh ch\u01B0a c\u00F3 d\u1EEF li\u1EC7u \u0111\u1EC3 x\u1EED l\u00FD!"), MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Exit Sub
    End If

    ApplyFitOnePageWideCore ws

    Application.StatusBar = Unesc("RinExcel Fix: \u0110ang t\u00EDnh chi\u1EC1u cao chu\u1EA9n cho to\u00E0n b\u1EA3ng...")
    SmartAutoFitRange ws, ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol)), ROW_PADDING_PT

    Application.StatusBar = Unesc("RinExcel Fix: \u0110ang qu\u00E9t v\u00E0 t\u00E1ch c\u00E1c d\u00F2ng tr\u00E0n trang...")
    splitCount = SplitOverflowRowsCore(ws, fRow, lRow, fCol, lCol)

    Application.StatusBar = Unesc("RinExcel Fix: \u0110ang d\u00E0n \u0111\u1EC1u kho\u1EA3ng tr\u1ED1ng gi\u1EEFa c\u00E1c trang...")
    balancedPages = BalanceAllPagesCore(ws, fRow, fCol, lCol)

    If GetRealUsedBounds(ws, fRow, lRow, fCol, lCol) Then
        On Error Resume Next
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol)).Address
        On Error GoTo ErrHandler
    End If

    EndFastMode
    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    ws.Cells(fRow, fCol).Select
    totalPages = GetHPageBreakCountSafe(ws) + 1
    On Error GoTo 0

    MsgBoxUni _
        Unesc("Ho\u00E0n t\u1EA5t x\u1EED l\u00FD d\u00E0n trang tr\u00EAn sheet: ") & ws.Name & vbCrLf & vbCrLf & _
        Unesc("\u2022 S\u1ED1 d\u00F2ng qu\u00E1 d\u00E0i \u0111\u00E3 t\u00E1ch g\u1ECDn sang trang k\u1EBF: ") & splitCount & vbCrLf & _
        Unesc("\u2022 S\u1ED1 trang \u0111\u00E3 c\u00E2n b\u1EB1ng d\u00E0n \u0111\u1EC1u kho\u1EA3ng tr\u1ED1ng: ") & balancedPages & vbCrLf & _
        Unesc("\u2022 T\u1ED5ng s\u1ED1 trang in ho\u00E0n ch\u1EC9nh: ") & totalPages & Unesc(" trang (v\u1EEBa kh\u00EDt 1 trang ngang)"), _
        MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
    Exit Sub

ErrHandler:
    If Not ws Is Nothing Then CleanupTempSheet ws.Parent
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i trong qu\u00E1 tr\u00ECnh t\u00E1ch d\u00F2ng tr\u00E0n trang: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_BalancePagesOnly()
    Dim ws As Worksheet
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    Dim balancedPages As Long

    Set ws = GetActiveWorksheetSafe(True, False)
    If ws Is Nothing Then Exit Sub

    BeginFastMode
    On Error GoTo ErrHandler

    If Not GetRealUsedBounds(ws, fRow, lRow, fCol, lCol) Then
        EndFastMode
        MsgBoxUni Unesc("Trang t\u00EDnh ch\u01B0a c\u00F3 d\u1EEF li\u1EC7u!"), MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Exit Sub
    End If

    ApplyFitOnePageWideCore ws
    balancedPages = BalanceAllPagesCore(ws, fRow, fCol, lCol)

    EndFastMode
    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 d\u00E0n \u0111\u1EC1u kho\u1EA3ng tr\u1ED1ng cu\u1ED1i trang cho ") & balancedPages & Unesc(" trang in!"), _
              MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
    Exit Sub
ErrHandler:
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi d\u00E0n \u0111\u1EC1u trang: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_AllInOne()
    Dim srcWs As Worksheet
    Dim ws As Worksheet
    Dim ansCopy As Long
    Dim ansAlign As Long
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    Dim splitCount As Long
    Dim balancedPages As Long
    Dim totalPages As Long
    Dim dataRng As Range

    Set srcWs = GetActiveWorksheetSafe(False, False)
    If srcWs Is Nothing Then Exit Sub

    ansCopy = MsgBoxUni( _
        Unesc("FIX TO\u00C0N B\u1ED8 1-CLICK (C\u0103n ch\u1EEF + Kh\u1EDBp \u00F4 g\u1ED9p + Fix nh\u1EA3y c\u1ED9t + T\u00E1ch d\u00F2ng tr\u00E0n trang + D\u00E0n \u0111\u1EC1u trang)") & vbCrLf & vbCrLf & _
        Unesc("B\u1EA1n c\u00F3 mu\u1ED1n ch\u1EA1y tr\u00EAn B\u1EA2N SAO SHEET M\u1EDAI (\u0111u\u00F4i _InAn) \u0111\u1EC3 gi\u1EEF an to\u00E0n tuy\u1EC7t \u0111\u1ED1i cho sheet g\u1ED1c kh\u00F4ng?") & vbCrLf & _
        Unesc("\u2022 YES (Khuy\u00EAn d\u00F9ng): T\u1EA1o sheet b\u1EA3n sao _InAn.") & vbCrLf & _
        Unesc("\u2022 NO: Ch\u1EC9nh tr\u1EF1c ti\u1EBFp tr\u00EAn sheet \u0111ang m\u1EDF.") & vbCrLf & _
        Unesc("\u2022 CANCEL: H\u1EE7y b\u1ECF."), _
        MB_YESNOCANCEL + MB_ICONQUESTION, Unesc("RinExcel Fix - Fix To\u00E0n B\u1ED9"))

    If ansCopy = IDCANCEL Then Exit Sub

    If ansCopy = IDYES Then
        If srcWs.Parent.ProtectStructure Then
            MsgBoxUni Unesc("Workbook \u0111ang b\u1ECB kh\u00F3a c\u1EA5u tr\u00FAc (Protect Workbook Structure) n\u00EAn kh\u00F4ng th\u1EC3 t\u1EA1o sheet b\u1EA3n sao. H\u00E3y m\u1EDF kh\u00F3a ho\u1EB7c ch\u1ECDn NO!"), _
                      MB_OK + MB_ICONWARNING, "RinExcel Fix"
            Exit Sub
        End If
    Else
        If srcWs.ProtectContents Then
            MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet). Vui l\u00F2ng m\u1EDF kh\u00F3a tr\u01B0\u1EDBc khi ch\u1EA1y!"), _
                      MB_OK + MB_ICONWARNING, "RinExcel Fix"
            Exit Sub
        End If
    End If

    ansAlign = MsgBoxUni( _
        Unesc("Ch\u1ECDn ki\u1EC3u c\u0103n ch\u1EC9nh ch\u1EEF cho to\u00E0n b\u1EA3ng d\u1EEF li\u1EC7u:") & vbCrLf & vbCrLf & _
        Unesc("\u2022 YES: C\u0103n ch\u1EEF ch\u00EDnh gi\u1EEFa \u00F4 (Ngang gi\u1EEFa + D\u1ECDc gi\u1EEFa) cho \u00F4 ng\u1EAFn, v\u00E0 t\u1EF1 \u0111\u1ED9ng D\u00E0n Ch\u1EEF \u0110\u1EC1u (Justify) cho c\u00E1c \u00F4 v\u0103n b\u1EA3n d\u00E0i.") & vbCrLf & _
        Unesc("\u2022 NO: Gi\u1EEF nguy\u00EAn c\u0103n l\u1EC1 ngang hi\u1EC7n t\u1EA1i, ch\u1EC9 c\u0103n gi\u1EEFa theo chi\u1EC1u d\u1ECDc (Vertical Center) + b\u1EADt WrapText.") & vbCrLf & _
        Unesc("\u2022 CANCEL: H\u1EE7y b\u1ECF."), _
        MB_YESNOCANCEL + MB_ICONQUESTION, Unesc("RinExcel Fix - Ki\u1EC3u C\u0103n Ch\u1EEF"))

    If ansAlign = IDCANCEL Then Exit Sub

    BeginFastMode
    On Error GoTo ErrHandler

    If ansCopy = IDYES Then
        Set ws = CreatePrintCopySheet(srcWs)
        If ws.ProtectContents Then
            EndFastMode
            MsgBoxUni Unesc("Sheet b\u1EA3n sao v\u1EABn \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet). Vui l\u00F2ng m\u1EDF kh\u00F3a \u1EDF sheet g\u1ED1c tr\u01B0\u1EDBc khi ch\u1EA1y!"), _
                      MB_OK + MB_ICONWARNING, "RinExcel Fix"
            Exit Sub
        End If
    Else
        Set ws = srcWs
    End If

    ws.Activate

    If Not GetRealUsedBounds(ws, fRow, lRow, fCol, lCol) Then
        EndFastMode
        MsgBoxUni Unesc("Trang t\u00EDnh ch\u01B0a c\u00F3 d\u1EEF li\u1EC7u \u0111\u1EC3 x\u1EED l\u00FD!"), MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Exit Sub
    End If

    Set dataRng = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol))

    Application.StatusBar = Unesc("RinExcel Fix [1/4]: \u0110ang c\u0103n ch\u1EEF v\u00E0 d\u00E0n \u0111\u1EC1u n\u1ED9i dung trong \u00F4...")
    If ansAlign = IDYES Then
        SmartAlignDataRange dataRng
    Else
        dataRng.VerticalAlignment = xlCenter
        dataRng.WrapText = True
    End If

    Application.StatusBar = Unesc("RinExcel Fix [2/4]: \u0110ang s\u1EEDa l\u1ED7i nh\u1EA3y c\u1ED9t & kh\u1EDBp chi\u1EC1u cao \u00F4 g\u1ED9p...")
    ApplyFitOnePageWideCore ws
    SmartAutoFitRange ws, dataRng, ROW_PADDING_PT

    Application.StatusBar = Unesc("RinExcel Fix [3/4]: \u0110ang t\u00E1ch th\u00F4ng minh c\u00E1c d\u00F2ng d\u00E0i tr\u00E0n trang...")
    splitCount = SplitOverflowRowsCore(ws, fRow, lRow, fCol, lCol)

    Application.StatusBar = Unesc("RinExcel Fix [4/4]: \u0110ang d\u00E0n \u0111\u1EC1u kho\u1EA3ng tr\u1ED1ng cho t\u1EA5t c\u1EA3 c\u00E1c trang...")
    balancedPages = BalanceAllPagesCore(ws, fRow, fCol, lCol)

    If GetRealUsedBounds(ws, fRow, lRow, fCol, lCol) Then
        On Error Resume Next
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol)).Address
        On Error GoTo ErrHandler
    End If

    EndFastMode
    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    ws.Cells(fRow, fCol).Select
    totalPages = GetHPageBreakCountSafe(ws) + 1
    On Error GoTo 0

    MsgBoxUni _
        Unesc("\u0110\u00C3 FIX XONG TO\u00C0N B\u1ED8 TRANG T\u00CDNH: ") & ws.Name & vbCrLf & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 c\u0103n ch\u1EC9nh ch\u1EEF & t\u1EF1 kh\u1EDBp chi\u1EC1u cao (k\u1EC3 c\u1EA3 \u00F4 g\u1ED9p).") & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 kh\u00F3a v\u1EEBa kh\u00EDt 1 trang ngang (h\u1EBFt nh\u1EA3y c\u1ED9t).") & vbCrLf & _
        Unesc("\u2022 S\u1ED1 d\u00F2ng d\u00E0i \u0111\u00E3 t\u00E1ch n\u1ED1i ti\u1EBFp qua trang sau: ") & splitCount & vbCrLf & _
        Unesc("\u2022 S\u1ED1 trang \u0111\u00E3 d\u00E0n \u0111\u1EC1u kh\u00F4ng c\u00F2n kho\u1EA3ng tr\u1EAFng h\u1EE5t: ") & balancedPages & vbCrLf & _
        Unesc("\u2022 T\u1ED5ng s\u1ED1 trang in: ") & totalPages & Unesc(" trang.") & vbCrLf & vbCrLf & _
        Unesc("M\u1EB9o: Nh\u1EA5n n\u00FAt 'Xem Tr\u01B0\u1EDBc In' tr\u00EAn thanh c\u00F4ng c\u1EE5 \u0111\u1EC3 ki\u1EC3m tra ngay k\u1EBFt qu\u1EA3!"), _
        MB_OK + MB_ICONINFORMATION, Unesc("RinExcel Fix - Ho\u00E0n T\u1EA5t")
    Exit Sub

ErrHandler:
    If Not ws Is Nothing Then CleanupTempSheet ws.Parent
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi ch\u1EA1y Fix To\u00E0n B\u1ED9: ") & Err.Description, MB_OK + MB_ICONWARNING, "RinExcel Fix"
End Sub

Public Sub Fix_ResetLayout()
    Dim ws As Worksheet
    Set ws = GetActiveWorksheetSafe(True, False)
    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    ws.ResetAllPageBreaks
    ws.PageSetup.PrintArea = ""
    ws.PageSetup.Zoom = 100
    ActiveWindow.View = xlNormalView
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 x\u00F3a ng\u1EAFt trang th\u1EE7 c\u00F4ng v\u00E0 kh\u00F4i ph\u1EE5c ch\u1EBF \u0111\u1ED9 hi\u1EC3n th\u1ECB b\u00ECnh th\u01B0\u1EDDng!"), _
              MB_OK + MB_ICONINFORMATION, "RinExcel Fix"
End Sub

Public Sub Fix_PrintPreview()
    Dim ws As Worksheet
    Set ws = GetActiveWorksheetSafe(False, False)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.PrintPreview
    On Error GoTo 0
End Sub


Public Sub Fix_PageNumbers()
    Dim ws As Worksheet
    Dim actionTag As String
    Dim isTop As Boolean
    Dim alignIdx As Long
    Dim fmtIdx As Long
    Dim fontSizePt As Long
    Dim hideFirst As Boolean
    Dim allSheets As Boolean
    Dim startAtNum As Long
    Dim sheetCount As Long

    Set ws = GetActiveWorksheetSafe(False, False)
    If ws Is Nothing Then Exit Sub

    On Error GoTo ErrForm
    frmExcelPageNumbers.Tag = "CANCEL"
    frmExcelPageNumbers.Show
    actionTag = CStr(frmExcelPageNumbers.Tag)

    If actionTag = "APPLY" Then
        isTop = CBool(frmExcelPageNumbers.optPosTop.Value)
        If CBool(frmExcelPageNumbers.optAlignLeft.Value) Then
            alignIdx = 0
        ElseIf CBool(frmExcelPageNumbers.optAlignRight.Value) Then
            alignIdx = 2
        Else
            alignIdx = 1
        End If

        fmtIdx = CLng(frmExcelPageNumbers.cboFormat.ListIndex)
        If fmtIdx < 0 Then fmtIdx = 0

        Select Case CLng(frmExcelPageNumbers.cboFontSize.ListIndex)
            Case 0: fontSizePt = 12
            Case 2: fontSizePt = 14
            Case Else: fontSizePt = 13
        End Select

        hideFirst = CBool(frmExcelPageNumbers.chkHideFirst.Value)
        allSheets = CBool(frmExcelPageNumbers.chkAllSheets.Value)
        startAtNum = ParsePositiveIntSafe(CStr(frmExcelPageNumbers.txtStartNum.Text), 1)

        Unload frmExcelPageNumbers

        BeginFastMode
        On Error GoTo ErrApply
        sheetCount = ApplyExcelPageNumbersCore(ws, isTop, alignIdx, fmtIdx, fontSizePt, hideFirst, allSheets, startAtNum)
        EndFastMode

        MsgBoxUni _
            Unesc("\u0110\u00E3 thi\u1EBFt l\u1EADp \u0111\u00E1nh s\u1ED1 trang in ho\u00E0n ch\u1EC9nh cho ") & sheetCount & Unesc(" trang t\u00EDnh (Worksheet)!") & vbCrLf & vbCrLf & _
            Unesc("\u2022 Ph\u00F4ng ch\u1EEF: Times New Roman, c\u1EE1 ") & CStr(fontSizePt) & "pt." & vbCrLf & _
            Unesc("\u2022 M\u1EB9o: B\u1EA5m n\u00FAt 'Xem Tr\u01B0\u1EDBc In' \u0111\u1EC3 ki\u1EC3m tra v\u1ECB tr\u00ED s\u1ED1 trang th\u1EF1c t\u1EBF!"), _
            MB_OK + MB_ICONINFORMATION, Unesc("RinExcel Fix - \u0110\u00E1nh S\u1ED1 Trang In")
        Exit Sub

    ElseIf actionTag = "CLEAR" Then
        allSheets = CBool(frmExcelPageNumbers.chkAllSheets.Value)
        Unload frmExcelPageNumbers

        BeginFastMode
        On Error GoTo ErrApply
        sheetCount = ClearExcelPageNumbersCore(ws, allSheets)
        EndFastMode

        MsgBoxUni _
            Unesc("\u0110\u00E3 x\u00F3a s\u1EA1ch s\u1ED1 trang \u1EDF \u0111\u1EA7u/ch\u00E2n trang cho ") & sheetCount & Unesc(" trang t\u00EDnh!"), _
            MB_OK + MB_ICONINFORMATION, Unesc("RinExcel Fix - \u0110\u00E1nh S\u1ED1 Trang In")
        Exit Sub
    Else
        Unload frmExcelPageNumbers
        Exit Sub
    End If

ErrForm:
    On Error Resume Next
    Unload frmExcelPageNumbers
    On Error GoTo 0
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 m\u1EDF h\u1ED9p tho\u1EA1i \u0110\u00E1nh s\u1ED1 trang: ") & Err.Description, MB_OK + MB_ICONWARNING, APP_NAME
    Exit Sub

ErrApply:
    EndFastMode
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi thi\u1EBFt l\u1EADp \u0111\u00E1nh s\u1ED1 trang in: ") & Err.Description, MB_OK + MB_ICONWARNING, APP_NAME
End Sub

Public Sub Fix_CheckUpdate()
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
            MB_YESNO + MB_ICONWARNING, Unesc("RinExcel Fix - Ki\u1EC3m Tra C\u1EADp Nh\u1EADt"))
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
            MB_YESNO + MB_ICONINFORMATION, Unesc("RinExcel Fix - Ki\u1EC3m Tra C\u1EADp Nh\u1EADt"))
        If ans = IDYES Then OpenUrlSafe APP_PAGE_URL
        Exit Sub
    End If

    cmp = CompareVersions(latestVer, APP_VERSION)
    If cmp > 0 Then
        ans = MsgBoxUni( _
            Unesc("\u0110\u00C3 C\u00D3 PHI\u00CAN B\u1EA2N M\u1EDAI: ") & APP_NAME & " v" & latestVer & "!" & vbCrLf & _
            Unesc("\u2022 Phi\u00EAn b\u1EA3n \u0111ang c\u00E0i tr\u00EAn m\u00E1y: v") & APP_VERSION & vbCrLf & vbCrLf & _
            Unesc("B\u1EA5m YES \u0111\u1EC3 m\u1EDF trang t\u1EA3i b\u1EA3n m\u1EDBi nh\u1EA5t ngay tr\u00EAn tr\u00ECnh duy\u1EC7t."), _
            MB_YESNO + MB_ICONINFORMATION, Unesc("RinExcel Fix - C\u00F3 B\u1EA3n C\u1EADp Nh\u1EADt M\u1EDBi"))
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
            MB_OK + MB_ICONINFORMATION, Unesc("RinExcel Fix - \u0110\u00E3 C\u1EADp Nh\u1EADt M\u1EDBi Nh\u1EA5t")
    End If
End Sub

Public Sub Fix_About()
    Dim msg As String
    Dim ans As Long

    msg = Unesc("RINEXCEL FIX v") & APP_VERSION & " (" & APP_RELEASE_DATE & ")" & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Unesc("Add-in Microsoft Excel (thu\u1ED9c b\u1ED9 RinFix Office Suite) c\u0103n \u00F4, t\u00E1ch d\u00F2ng tr\u00E0n trang & \u0111\u00E1nh s\u1ED1 trang in chu\u1EA9n.") & vbCrLf & vbCrLf & _
          Unesc("\u2022 B\u1EA3n quy\u1EC1n: Copyright \u00A9 Ti\u1EBFn Ph\u1EA1m") & vbCrLf & _
          Unesc("\u2022 Trang ch\u1EE7: ") & APP_WEBSITE & vbCrLf & _
          Unesc("\u2022 Facebook: ") & APP_FACEBOOK & vbCrLf & vbCrLf & _
          Unesc("T\u00EDnh n\u0103ng n\u1ED5i b\u1EADt:") & vbCrLf & _
          Unesc("  + Fix To\u00E0n B\u1ED9 1-Click (Ctrl+Shift+F): C\u0103n gi\u1EEFa/d\u00E0n \u0111\u1EC1u, kh\u1EDBp chi\u1EC1u cao \u00F4 g\u1ED9p, v\u1EEBa 1 trang ngang, t\u00E1ch d\u00F2ng d\u00E0i tr\u00E0n trang & d\u00E0n \u0111\u1EC1u trang.") & vbCrLf & _
          Unesc("  + B\u1EA3ng \u0110\u00E1nh S\u1ED1 Trang In chu\u1EA9n Ngh\u1ECB \u0111\u1ECBnh 30 (h\u1ED7 tr\u1EE3 \u1EA9n trang \u0111\u1EA7u & \u00E1p d\u1EE5ng to\u00E0n b\u1ED9 Workbook).") & vbCrLf & _
          Unesc("  + Ki\u1EC3m tra c\u1EADp nh\u1EADt tr\u1EF1c tuy\u1EBFn an to\u00E0n.") & vbCrLf & vbCrLf & _
          Unesc("B\u1EA1n c\u00F3 mu\u1ED1n m\u1EDF trang ch\u1EE7 ") & APP_WEBSITE & Unesc(" tr\u00EAn tr\u00ECnh duy\u1EC7t kh\u00F4ng?")

    ans = MsgBoxUni(msg, MB_YESNO + MB_ICONINFORMATION, Unesc("RinExcel Fix - Th\u00F4ng Tin B\u1EA3n Quy\u1EC1n"))
    If ans = IDYES Then OpenUrlSafe APP_WEBSITE
End Sub

Public Sub Fix_ShowHelp()
    Dim msg As String
    msg = Unesc("RINEXCEL FIX v") & APP_VERSION & Unesc(" - H\u01AF\u1EDANG D\u1EAAN S\u1EEC D\u1EE4NG NHANH") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Unesc("1. C\u0103n Gi\u1EEFa \u00D4 / D\u00E0n Ch\u1EEF \u0110\u1EC1u / Kh\u1EDBp Chi\u1EC1u Cao: C\u0103n \u00F4 chu\u1EA9n, \u0111o ch\u00EDnh x\u00E1c \u00F4 g\u1ED9p & ch\u1EEF \u0111\u1EADm/th\u01B0\u1EDDng h\u1ED7n h\u1EE3p.") & vbCrLf & _
          Unesc("2. Fix Nh\u1EA3y C\u1ED9t: Kh\u00F3a v\u1EEBa kh\u00EDt 1 trang ngang, b\u1ECF trang tr\u1EAFng th\u1EEBa.") & vbCrLf & _
          Unesc("3. T\u00E1ch D\u00F2ng Tr\u00E0n Trang & D\u00E0n \u0110\u1EC1u Trang: T\u00E1ch ph\u1EA7n v\u1EEBa \u0111\u1EE7 \u1EDF trang tr\u01B0\u1EDBc, ph\u1EA7n thi\u1EBFu nh\u1EA3y sang trang sau cho to\u00E0n b\u1EA3ng.") & vbCrLf & _
          Unesc("4. \u0110\u00E1nh S\u1ED1 Trang: Thi\u1EBFt l\u1EADp s\u1ED1 trang \u0111\u1EA7u/cu\u1ED1i trang in (Times New Roman 12-14pt, \u1EA9n trang 1 chu\u1EA9n N\u011030).") & vbCrLf & _
          Unesc("5. Fix To\u00E0n B\u1ED9 (Ctrl+Shift+F): Ch\u1EA1y tr\u1ECDn g\u00F3i tr\u00EAn sheet b\u1EA3n sao '_InAn' gi\u1EEF nguy\u00EAn 100% c\u00F4ng th\u1EE9c g\u1ED1c.") & vbCrLf & _
          Unesc("6. C\u1EADp Nh\u1EADt / B\u1EA3n Quy\u1EC1n: Ki\u1EC3m tra b\u1EA3n m\u1EDBi t\u1EEB rinpt95.github.io/app/ & xem th\u00F4ng tin t\u00E1c gi\u1EA3.")
    MsgBoxUni msg, MB_OK + MB_ICONINFORMATION, Unesc("RinExcel Fix - H\u01B0\u1EDBng D\u1EABn")
End Sub

' ==============================================================================
' PHAN 3: LOI THUAT TOAN XU LY THONG MINH (CORE ENGINE)
' ==============================================================================

Private Sub SmartAlignDataRange(ByVal rng As Range)
    Dim c As Range
    Dim txt As String
    Dim processed As Object
    Dim topAddr As String
    Dim targetCell As Range

    Set processed = CreateObject("Scripting.Dictionary")

    rng.VerticalAlignment = xlCenter
    rng.WrapText = True

    For Each c In rng.Cells
        If c.MergeCells Then
            topAddr = c.MergeArea.Cells(1, 1).Address
        Else
            topAddr = c.Address
        End If

        If Not processed.Exists(topAddr) Then
            processed.Add topAddr, True
            Set targetCell = rng.Worksheet.Range(topAddr)

            If Not IsError(targetCell.Value) And Not IsEmpty(targetCell.Value) Then
                txt = CStr(targetCell.Value)
                If Len(Trim$(txt)) > 0 Then
                    If Not IsNumeric(targetCell.Value) And Not IsDate(targetCell.Value) Then
                        If Len(txt) >= 55 Or InStr(txt, vbLf) > 0 Then
                            If targetCell.MergeCells Then
                                targetCell.MergeArea.HorizontalAlignment = xlJustify
                            Else
                                targetCell.HorizontalAlignment = xlJustify
                            End If
                        Else
                            If targetCell.MergeCells Then
                                targetCell.MergeArea.HorizontalAlignment = xlCenter
                            Else
                                targetCell.HorizontalAlignment = xlCenter
                            End If
                        End If
                    Else
                        If targetCell.MergeCells Then
                            targetCell.MergeArea.HorizontalAlignment = xlCenter
                        Else
                            targetCell.HorizontalAlignment = xlCenter
                        End If
                    End If
                End If
            End If
        End If
    Next c
End Sub

Private Sub ApplyFitOnePageWideCore(ByVal ws As Worksheet)
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    On Error Resume Next
    ws.ResetAllPageBreaks

    If GetRealUsedBounds(ws, fRow, lRow, fCol, lCol) Then
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol)).Address
    End If

    Application.PrintCommunication = False
    With ws.PageSetup
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterVertically = False
    End With
    Application.PrintCommunication = True
    On Error GoTo 0
End Sub

' Tu dong tinh chieu cao dong chinh xac cho ca o thuong, o gop (MergeCells) & o RichText
Private Sub SmartAutoFitRange(ByVal ws As Worksheet, ByVal rng As Range, ByVal padPt As Double)
    Dim tmpWs As Worksheet
    Dim firstR As Long, lastR As Long, firstC As Long, lastC As Long
    Dim r As Long

    Set tmpWs = GetOrCreateTempSheet(ws.Parent)

    firstR = rng.Row
    lastR = rng.Row + rng.Rows.Count - 1
    firstC = rng.Column
    lastC = rng.Column + rng.Columns.Count - 1

    ws.Rows(firstR & ":" & lastR).AutoFit

    For r = firstR To lastR
        If Not ws.Rows(r).Hidden Then
            SmartAutoFitSingleRow ws, r, firstC, lastC, padPt, tmpWs
        End If
    Next r

    CleanupTempSheet ws.Parent
End Sub

Private Sub SmartAutoFitSingleRow(ByVal ws As Worksheet, ByVal r As Long, _
                                  ByVal firstC As Long, ByVal lastC As Long, _
                                  ByVal padPt As Double, ByVal tmpWs As Worksheet)
    Dim maxH As Double
    Dim c As Long
    Dim cell As Range
    Dim ma As Range
    Dim reqH As Double
    Dim hasContent As Boolean

    ws.Rows(r).AutoFit
    maxH = ws.Rows(r).RowHeight
    hasContent = False

    c = firstC
    Do While c <= lastC
        Set cell = ws.Cells(r, c)
        If cell.MergeCells Then
            Set ma = cell.MergeArea
            If ma.Rows.Count = 1 And ma.Row = r And ma.Column = c Then
                If Len(GetCellTextSafe(cell)) > 0 Then
                    hasContent = True
                    reqH = MeasureCellRequiredHeight(cell, GetCellTextSafe(cell), tmpWs)
                    If reqH > maxH Then maxH = reqH
                End If
            End If
            c = ma.Column + ma.Columns.Count
        Else
            If Len(GetCellTextSafe(cell)) > 0 Then
                hasContent = True
                If cell.WrapText Then
                    reqH = MeasureCellRequiredHeight(cell, GetCellTextSafe(cell), tmpWs)
                    If reqH > maxH Then maxH = reqH
                End If
            End If
            c = c + 1
        End If
    Loop

    If hasContent Then
        maxH = maxH + padPt
        If maxH > MAX_EXCEL_ROW_HEIGHT Then maxH = MAX_EXCEL_ROW_HEIGHT
        If maxH < 16# Then maxH = 16#
        ws.Rows(r).RowHeight = maxH
    End If
End Sub

' Do chieu cao chinh xac (points) - an toan 100% voi o Rich Text (Font.* co the la Null!)
Private Function MeasureCellRequiredHeight(ByVal cell As Range, ByVal txt As String, ByVal tmpWs As Worksheet) As Double
    Dim targetWidthPt As Double
    Dim tmpCell As Range
    Dim fName As Variant
    Dim fSize As Variant
    Dim fBold As Variant
    Dim fItalic As Variant

    If Len(txt) = 0 Then
        MeasureCellRequiredHeight = 15#
        Exit Function
    End If

    Set tmpCell = tmpWs.Range("A1")

    If cell.MergeCells Then
        targetWidthPt = cell.MergeArea.Width
    Else
        targetWidthPt = cell.Width
    End If

    If targetWidthPt < 12# Then targetWidthPt = 12#
    SetColumnWidthPoints tmpWs.Columns(1), targetWidthPt

    On Error Resume Next
    fName = cell.Font.Name
    fSize = cell.Font.Size
    fBold = cell.Font.Bold
    fItalic = cell.Font.Italic

    With tmpCell
        .ClearContents
        If IsNull(fName) Or IsEmpty(fName) Or CStr(fName) = "" Then
            .Font.Name = Application.StandardFont
        Else
            .Font.Name = CStr(fName)
        End If
        If IsNull(fSize) Or IsEmpty(fSize) Or Val(fSize) <= 0 Then
            .Font.Size = Application.StandardFontSize
        Else
            .Font.Size = CDbl(fSize)
        End If
        ' Neu o co chu tron dam/thuong (Null) -> do theo Bold=True de khong bao gio bi thieu chieu cao
        If IsNull(fBold) Or IsEmpty(fBold) Then
            .Font.Bold = True
        Else
            .Font.Bold = CBool(fBold)
        End If
        If IsNull(fItalic) Or IsEmpty(fItalic) Then
            .Font.Italic = False
        Else
            .Font.Italic = CBool(fItalic)
        End If
        .WrapText = True
        .HorizontalAlignment = cell.HorizontalAlignment
        .IndentLevel = cell.IndentLevel
        .Value = "'" & txt
    End With

    tmpWs.Rows(1).AutoFit
    MeasureCellRequiredHeight = tmpWs.Rows(1).RowHeight
    On Error GoTo 0

    If MeasureCellRequiredHeight < 15# Then MeasureCellRequiredHeight = 15#
End Function

Private Sub SetColumnWidthPoints(ByVal col As Range, ByVal targetPt As Double)
    Dim i As Long
    Dim curPt As Double
    Dim curCw As Double

    On Error Resume Next
    If col.ColumnWidth <= 0 Then col.ColumnWidth = 10
    For i = 1 To 4
        curPt = col.Width
        If curPt <= 0 Then Exit For
        If Abs(curPt - targetPt) < 0.6 Then Exit For
        curCw = col.ColumnWidth * (targetPt / curPt)
        If curCw < 0.5 Then curCw = 0.5
        If curCw > 255 Then curCw = 255
        col.ColumnWidth = curCw
    Next i
    On Error GoTo 0
End Sub

' ==============================================================================
' PHAN 4: THUAT TOAN TACH DONG TRAN TRANG THONG MINH (SMART PAGE BREAK SPLIT)
' ==============================================================================

Private Function SplitOverflowRowsCore(ByVal ws As Worksheet, ByVal fRow As Long, _
                                       ByRef lRow As Long, ByVal fCol As Long, _
                                       ByVal lCol As Long) As Long
    Dim tmpWs As Worksheet
    Dim k As Long
    Dim splitCount As Long
    Dim safetyLoop As Long
    Dim pbRow As Long
    Dim prevStartRow As Long
    Dim maxFitH As Double
    Dim origH As Double

    Set tmpWs = GetOrCreateTempSheet(ws.Parent)

    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    ws.DisplayPageBreaks = True
    On Error GoTo 0

    k = 1
    splitCount = 0
    safetyLoop = 0

    Do While k <= GetHPageBreakCountSafe(ws) And safetyLoop < 500
        safetyLoop = safetyLoop + 1

        pbRow = GetHPageBreakRowSafe(ws, k)
        If pbRow <= 0 Then Exit Do

        If k = 1 Then
            prevStartRow = fRow
        Else
            prevStartRow = GetHPageBreakRowSafe(ws, k - 1)
            If prevStartRow <= 0 Then prevStartRow = fRow
        End If

        If pbRow > prevStartRow Then
            origH = ws.Rows(pbRow).RowHeight
            If origH >= (MIN_SPLIT_SPACE_PT + 4#) Then
                maxFitH = FindExactRemainingHeightOnPage(ws, k, pbRow, origH)

                If maxFitH >= MIN_SPLIT_SPACE_PT And maxFitH < (origH - 3#) Then
                    If CanSplitRow(ws, pbRow, fCol, lCol, maxFitH, tmpWs) Then
                        If PerformSmartRowSplit(ws, k, pbRow, fRow, lRow, fCol, lCol, maxFitH, tmpWs) Then
                            splitCount = splitCount + 1
                        End If
                    End If
                End If
            End If
        End If

        k = k + 1
        DoEvents
    Loop

    CleanupTempSheet ws.Parent
    SplitOverflowRowsCore = splitCount
End Function

Private Function FindExactRemainingHeightOnPage(ByVal ws As Worksheet, ByVal k As Long, _
                                                ByVal r As Long, ByVal origH As Double) As Double
    Dim lo As Double, hi As Double, midH As Double
    Dim i As Long

    ws.Rows(r).RowHeight = 16#
    If Not RowFitsOnPage(ws, k, r) Then
        ws.Rows(r).RowHeight = origH
        FindExactRemainingHeightOnPage = 0#
        Exit Function
    End If

    lo = 16#
    hi = origH
    For i = 1 To 8
        midH = (lo + hi) / 2#
        ws.Rows(r).RowHeight = midH
        If RowFitsOnPage(ws, k, r) Then
            lo = midH
        Else
            hi = midH
        End If
    Next i

    ws.Rows(r).RowHeight = origH
    FindExactRemainingHeightOnPage = Int(lo) - 2#
End Function

Private Function RowFitsOnPage(ByVal ws As Worksheet, ByVal k As Long, ByVal r As Long) As Boolean
    Dim cnt As Long
    Dim breakRow As Long
    cnt = GetHPageBreakCountSafe(ws)
    If cnt < k Then
        RowFitsOnPage = True
    Else
        breakRow = GetHPageBreakRowSafe(ws, k)
        RowFitsOnPage = (breakRow <= 0 Or breakRow > r)
    End If
End Function

Private Function CanSplitRow(ByVal ws As Worksheet, ByVal r As Long, _
                             ByVal fCol As Long, ByVal lCol As Long, _
                             ByVal maxFitH As Double, ByVal tmpWs As Worksheet) As Boolean
    Dim c As Long
    Dim cell As Range
    Dim txt As String
    Dim hasSplittableCell As Boolean

    hasSplittableCell = False
    c = fCol
    Do While c <= lCol
        Set cell = ws.Cells(r, c)
        If cell.MergeCells Then
            If cell.MergeArea.Rows.Count > 1 Then
                CanSplitRow = False
                Exit Function
            End If
            txt = GetCellTextSafe(cell)
            If Len(txt) >= 15 And Not IsNumeric(cell.Value) Then
                If MeasureCellRequiredHeight(cell, txt, tmpWs) + ROW_PADDING_PT > maxFitH Then
                    hasSplittableCell = True
                End If
            End If
            c = cell.MergeArea.Column + cell.MergeArea.Columns.Count
        Else
            txt = GetCellTextSafe(cell)
            If Len(txt) >= 15 And Not IsNumeric(cell.Value) Then
                If MeasureCellRequiredHeight(cell, txt, tmpWs) + ROW_PADDING_PT > maxFitH Then
                    hasSplittableCell = True
                End If
            End If
            c = c + 1
        End If
    Loop

    CanSplitRow = hasSplittableCell
End Function

Private Function PerformSmartRowSplit(ByVal ws As Worksheet, ByVal k As Long, _
                                      ByVal r As Long, ByVal fRow As Long, _
                                      ByRef lRow As Long, ByVal fCol As Long, _
                                      ByVal lCol As Long, ByVal maxFitH As Double, _
                                      ByVal tmpWs As Worksheet) As Boolean
    Dim c As Long
    Dim cellTop As Range
    Dim cellBot As Range
    Dim txt As String
    Dim part1 As String, part2 As String
    Dim targetTextH As Double
    Dim anySplit As Boolean
    Dim origTexts As Object
    Dim stepCols As Long
    Dim reqH As Double
    Dim retry As Long
    Dim colKey As Variant

    Set origTexts = CreateObject("Scripting.Dictionary")

    ' Chen dong moi ngay duoi dong r & cap nhat ngay PrintArea de dong moi nam tron trong vung in!
    ws.Rows(r + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    lRow = lRow + 1
    On Error Resume Next
    ws.PageSetup.PrintArea = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol)).Address
    On Error GoTo 0

    ws.Rows(r).Copy
    ws.Rows(r + 1).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    ws.Rows(r + 1).ClearContents

    targetTextH = maxFitH - ROW_PADDING_PT
    If targetTextH < 14# Then targetTextH = 14#

    anySplit = False
    c = fCol
    Do While c <= lCol
        Set cellTop = ws.Cells(r, c)
        Set cellBot = ws.Cells(r + 1, c)

        If cellTop.MergeCells Then
            stepCols = cellTop.MergeArea.Columns.Count
        Else
            stepCols = 1
        End If

        txt = GetCellTextSafe(cellTop)
        If Len(txt) > 0 And Not IsNumeric(cellTop.Value) Then
            reqH = MeasureCellRequiredHeight(cellTop, txt, tmpWs)

            If reqH > targetTextH Then
                origTexts(c) = txt
                SplitTextToFitHeight cellTop, txt, targetTextH, tmpWs, part1, part2

                If Len(part1) > 0 And Len(part2) > 0 Then
                    SafeSetCellText cellTop, part1
                    SafeSetCellText cellBot, part2
                    cellTop.WrapText = True
                    cellBot.WrapText = True
                    anySplit = True
                End If
            End If
        End If

        c = c + stepCols
    Loop

    If Not anySplit Then
        ws.Rows(r + 1).Delete
        lRow = lRow - 1
        On Error Resume Next
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol)).Address
        On Error GoTo 0
        PerformSmartRowSplit = False
        Exit Function
    End If

    SmartAutoFitSingleRow ws, r, fCol, lCol, ROW_PADDING_PT, tmpWs
    SmartAutoFitSingleRow ws, r + 1, fCol, lCol, ROW_PADDING_PT, tmpWs

    ' Tu kiem chung voi engine ngat trang that cua Excel bang van ban goc
    retry = 0
    Do While Not RowFitsOnPage(ws, k, r) And retry < 6
        retry = retry + 1
        targetTextH = targetTextH - 12#
        If targetTextH < 12# Then Exit Do

        For Each colKey In origTexts.Keys
            Set cellTop = ws.Cells(r, CLng(colKey))
            Set cellBot = ws.Cells(r + 1, CLng(colKey))
            SplitTextToFitHeight cellTop, CStr(origTexts(colKey)), targetTextH, tmpWs, part1, part2
            If Len(part1) > 0 And Len(part2) > 0 Then
                SafeSetCellText cellTop, part1
                SafeSetCellText cellBot, part2
            End If
        Next colKey

        SmartAutoFitSingleRow ws, r, fCol, lCol, ROW_PADDING_PT, tmpWs
        SmartAutoFitSingleRow ws, r + 1, fCol, lCol, ROW_PADDING_PT, tmpWs
    Loop

    If Not RowFitsOnPage(ws, k, r) Then
        If ws.Rows(r).RowHeight > maxFitH And maxFitH >= 15# Then
            ws.Rows(r).RowHeight = maxFitH
        End If
    End If

    PerformSmartRowSplit = True
End Function

' Ghi van ban an toan vao o Excel (chong loi 1004 / #NAME? khi chuoi bat dau bang "-", "+", "=", "@")
Private Sub SafeSetCellText(ByVal targetCell As Range, ByVal txt As String)
    Dim firstCh As String
    If Len(txt) = 0 Then
        targetCell.Value = ""
        Exit Sub
    End If
    firstCh = Left$(txt, 1)
    If firstCh = "=" Or firstCh = "+" Or firstCh = "-" Or firstCh = "@" Or firstCh = "'" Then
        targetCell.Value = "'" & txt
    Else
        targetCell.Value = txt
    End If
End Sub

Private Sub SplitTextToFitHeight(ByVal cell As Range, ByVal fullText As String, _
                                 ByVal targetH As Double, ByVal tmpWs As Worksheet, _
                                 ByRef outPart1 As String, ByRef outPart2 As String)
    Dim tokens() As String
    Dim nTokens As Long
    Dim lo As Long, hi As Long, midIdx As Long, bestIdx As Long
    Dim cand As String
    Dim h As Double

    tokens = TokenizeText(fullText, nTokens)
    If nTokens <= 1 Then
        outPart1 = ""
        outPart2 = ""
        Exit Sub
    End If

    lo = 1
    hi = nTokens - 1
    bestIdx = 0

    Do While lo <= hi
        midIdx = (lo + hi) \ 2
        cand = JoinTokens(tokens, 1, midIdx)
        h = MeasureCellRequiredHeight(cell, cand, tmpWs)
        If h <= targetH Then
            bestIdx = midIdx
            lo = midIdx + 1
        Else
            hi = midIdx - 1
        End If
    Loop

    If bestIdx <= 0 Or bestIdx >= nTokens Then
        outPart1 = ""
        outPart2 = ""
    Else
        outPart1 = TrimEdgeWhitespace(JoinTokens(tokens, 1, bestIdx))
        outPart2 = TrimEdgeWhitespace(JoinTokens(tokens, bestIdx + 1, nTokens))
    End If
End Sub

Private Function TokenizeText(ByVal s As String, ByRef outCount As Long) As String()
    Dim norm As String
    Dim lines() As String
    Dim res() As String
    Dim cap As Long
    Dim i As Long, j As Long
    Dim words() As String

    norm = Replace(s, vbCrLf, vbLf)
    norm = Replace(norm, vbCr, vbLf)
    lines = Split(norm, vbLf)

    cap = 64
    ReDim res(1 To cap)
    outCount = 0

    For i = LBound(lines) To UBound(lines)
        If i > LBound(lines) Then
            outCount = outCount + 1
            If outCount > cap Then cap = cap * 2: ReDim Preserve res(1 To cap)
            res(outCount) = vbLf
        End If

        If Len(lines(i)) > 0 Then
            words = Split(lines(i), " ")
            For j = LBound(words) To UBound(words)
                outCount = outCount + 1
                If outCount > cap Then cap = cap * 2: ReDim Preserve res(1 To cap)
                If j = LBound(words) Then
                    res(outCount) = words(j)
                Else
                    res(outCount) = " " & words(j)
                End If
            Next j
        End If
    Next i

    If outCount > 0 Then
        ReDim Preserve res(1 To outCount)
    End If
    TokenizeText = res
End Function

Private Function JoinTokens(ByRef tokens() As String, ByVal idxStart As Long, ByVal idxEnd As Long) As String
    Dim i As Long
    Dim parts() As String
    Dim cnt As Long
    cnt = idxEnd - idxStart + 1
    If cnt <= 0 Then
        JoinTokens = ""
        Exit Function
    End If
    ReDim parts(0 To cnt - 1)
    For i = 0 To cnt - 1
        parts(i) = tokens(idxStart + i)
    Next i
    JoinTokens = Join(parts, "")
End Function

Private Function TrimEdgeWhitespace(ByVal s As String) As String
    Do While Len(s) > 0
        If Left$(s, 1) = " " Or Left$(s, 1) = vbLf Or Left$(s, 1) = vbTab Then
            s = Mid$(s, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(s) > 0
        If Right$(s, 1) = " " Or Right$(s, 1) = vbLf Or Right$(s, 1) = vbTab Then
            s = Left$(s, Len(s) - 1)
        Else
            Exit Do
        End If
    Loop
    TrimEdgeWhitespace = s
End Function

' ==============================================================================
' PHAN 5: DAN DEU KHOANG TRONG CON DU TREN MOI TRANG IN
' ==============================================================================

Private Function BalanceAllPagesCore(ByVal ws As Worksheet, ByVal fRow As Long, _
                                     ByVal fCol As Long, ByVal lCol As Long) As Long
    Dim totalBreaks As Long
    Dim k As Long
    Dim startR As Long, endR As Long
    Dim curBreakRow As Long
    Dim balancedCnt As Long

    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    ws.DisplayPageBreaks = True
    On Error GoTo 0

    totalBreaks = GetHPageBreakCountSafe(ws)
    balancedCnt = 0

    For k = 1 To totalBreaks
        curBreakRow = GetHPageBreakRowSafe(ws, k)
        If curBreakRow <= 0 Then Exit For

        If k = 1 Then
            startR = fRow
        Else
            startR = GetHPageBreakRowSafe(ws, k - 1)
            If startR <= 0 Then startR = fRow
        End If
        endR = curBreakRow - 1

        If endR > startR Then
            If BalanceSinglePage(ws, k, startR, endR) Then
                balancedCnt = balancedCnt + 1
            End If
        End If
    Next k

    BalanceAllPagesCore = balancedCnt
End Function

Private Function BalanceSinglePage(ByVal ws As Worksheet, ByVal k As Long, _
                                   ByVal startR As Long, ByVal endR As Long) As Boolean
    Dim origPbRow As Long
    Dim origHeights() As Double
    Dim visCount As Long
    Dim r As Long
    Dim lo As Double, hi As Double, midExtra As Double, bestExtra As Double
    Dim iter As Long
    Dim checkPbRow As Long

    origPbRow = GetHPageBreakRowSafe(ws, k)
    If origPbRow <= 0 Then
        BalanceSinglePage = False
        Exit Function
    End If

    ReDim origHeights(startR To endR)
    visCount = 0

    For r = startR To endR
        origHeights(r) = ws.Rows(r).RowHeight
        If Not ws.Rows(r).Hidden Then visCount = visCount + 1
    Next r

    If visCount <= 0 Then
        BalanceSinglePage = False
        Exit Function
    End If

    lo = 0#
    hi = MAX_EXTRA_PAD_PER_ROW
    bestExtra = 0#

    For iter = 1 To 6
        midExtra = (lo + hi) / 2#
        ApplyExtraHeight ws, startR, endR, origHeights, midExtra

        ' Khong gop And tren HPageBreaks(k) de tranh loi Subscript out of range (Error 9) trong VBA!
        checkPbRow = GetHPageBreakRowSafe(ws, k)
        If checkPbRow = origPbRow Then
            bestExtra = midExtra
            lo = midExtra
        Else
            hi = midExtra
        End If
    Next iter

    If bestExtra > 0.5 Then
        bestExtra = bestExtra - 0.25
        ApplyExtraHeight ws, startR, endR, origHeights, bestExtra
        BalanceSinglePage = True
    Else
        ApplyExtraHeight ws, startR, endR, origHeights, 0#
        BalanceSinglePage = False
    End If
End Function

Private Sub ApplyExtraHeight(ByVal ws As Worksheet, ByVal startR As Long, ByVal endR As Long, _
                             ByRef origHeights() As Double, ByVal extraPt As Double)
    Dim r As Long
    Dim newH As Double
    For r = startR To endR
        If Not ws.Rows(r).Hidden Then
            newH = origHeights(r) + extraPt
            If newH > MAX_EXCEL_ROW_HEIGHT Then newH = MAX_EXCEL_ROW_HEIGHT
            ws.Rows(r).RowHeight = newH
        End If
    Next r
End Sub

' ==============================================================================
' PHAN 6: HAM TIEN ICH AN TOAN & HO TRO UNICODE TIENG VIET CHUAN
' ==============================================================================

Private Function GetHPageBreakCountSafe(ByVal ws As Worksheet) As Long
    On Error GoTo ErrPbCnt
    GetHPageBreakCountSafe = ws.HPageBreaks.Count
    Exit Function
ErrPbCnt:
    GetHPageBreakCountSafe = 0
End Function

Private Function GetHPageBreakRowSafe(ByVal ws As Worksheet, ByVal k As Long) As Long
    On Error GoTo ErrPbRow
    If k < 1 Then
        GetHPageBreakRowSafe = 0
        Exit Function
    End If
    If ws.HPageBreaks.Count < k Then
        GetHPageBreakRowSafe = 0
        Exit Function
    End If
    GetHPageBreakRowSafe = ws.HPageBreaks(k).Location.Row
    Exit Function
ErrPbRow:
    GetHPageBreakRowSafe = 0
End Function

Private Function GetActiveWorksheetSafe(ByVal requireEditable As Boolean, ByVal requireUnprotectedWb As Boolean) As Worksheet
    If ActiveWorkbook Is Nothing Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u1EC7p Excel tr\u01B0\u1EDBc khi s\u1EED d\u1EE5ng RinExcel Fix!"), _
                  MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Set GetActiveWorksheetSafe = Nothing
        Exit Function
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        MsgBoxUni Unesc("Ch\u1EE9c n\u0103ng n\u00E0y ch\u1EC9 ho\u1EA1t \u0111\u1ED9ng tr\u00EAn trang t\u00EDnh (Worksheet)!"), _
                  MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Set GetActiveWorksheetSafe = Nothing
        Exit Function
    End If
    If requireEditable And ActiveSheet.ProtectContents Then
        MsgBoxUni Unesc("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a b\u1EA3o v\u1EC7 (Protect Sheet). Vui l\u00F2ng v\u00E0o Review -> Unprotect Sheet tr\u01B0\u1EDBc khi th\u1EF1c hi\u1EC7n!"), _
                  MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Set GetActiveWorksheetSafe = Nothing
        Exit Function
    End If
    If requireUnprotectedWb And ActiveWorkbook.ProtectStructure Then
        MsgBoxUni Unesc("Workbook \u0111ang b\u1ECB kh\u00F3a c\u1EA5u tr\u00FAc (Protect Workbook Structure). Vui l\u00F2ng m\u1EDF kh\u00F3a tr\u01B0\u1EDBc khi th\u1EF1c hi\u1EC7n!"), _
                  MB_OK + MB_ICONWARNING, "RinExcel Fix"
        Set GetActiveWorksheetSafe = Nothing
        Exit Function
    End If
    Set GetActiveWorksheetSafe = ActiveSheet
End Function

' Gioi han vung chon trong bien du lieu that (tranh treo may neu bam nguyen cot A:A / nguyen bang!)
Private Function GetTargetRange(ByVal ws As Worksheet) As Range
    Dim sel As Range
    Dim usedRng As Range
    Dim clipped As Range
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    Dim hasData As Boolean

    hasData = GetRealUsedBounds(ws, fRow, lRow, fCol, lCol)
    If hasData Then
        Set usedRng = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol))
    End If

    If TypeOf Selection Is Range Then
        Set sel = Selection
        If sel.Cells.CountLarge > 1 Then
            ' Neu nguoi dung chon nguyen cot/hang qua lon (> 50000 o) -> tu dong cat gon trong vung co du lieu
            If hasData And (sel.Cells.CountLarge > 50000 Or sel.Rows.Count > lRow + 50 Or sel.Columns.Count > lCol + 50) Then
                Set clipped = Application.Intersect(sel, usedRng)
                If Not clipped Is Nothing Then
                    Set GetTargetRange = clipped
                    Exit Function
                End If
            End If
            Set GetTargetRange = sel
            Exit Function
        End If
    End If

    If hasData Then
        Set GetTargetRange = usedRng
    Else
        Set GetTargetRange = sel
    End If
End Function

Private Function GetRealUsedBounds(ByVal ws As Worksheet, _
                                   ByRef fRow As Long, ByRef lRow As Long, _
                                   ByRef fCol As Long, ByRef lCol As Long) As Boolean
    Dim firstCell As Range, lastRowCell As Range, lastColCell As Range, firstColCell As Range
    Dim c As Long, r As Long
    Dim ma As Range

    On Error Resume Next
    Set firstCell = ws.Cells.Find(What:="*", After:=ws.Cells(ws.Rows.Count, ws.Columns.Count), _
                                  LookIn:=xlFormulas, LookAt:=xlPart, _
                                  SearchOrder:=xlByRows, SearchDirection:=xlNext)
    Set lastRowCell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), _
                                    LookIn:=xlFormulas, LookAt:=xlPart, _
                                    SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    Set lastColCell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), _
                                    LookIn:=xlFormulas, LookAt:=xlPart, _
                                    SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    Set firstColCell = ws.Cells.Find(What:="*", After:=ws.Cells(ws.Rows.Count, ws.Columns.Count), _
                                     LookIn:=xlFormulas, LookAt:=xlPart, _
                                     SearchOrder:=xlByColumns, SearchDirection:=xlNext)
    On Error GoTo 0

    If firstCell Is Nothing Or lastRowCell Is Nothing Or lastColCell Is Nothing Then
        GetRealUsedBounds = False
        Exit Function
    End If

    fRow = firstCell.Row
    lRow = lastRowCell.Row
    lCol = lastColCell.Column
    If Not firstColCell Is Nothing Then
        fCol = firstColCell.Column
    Else
        fCol = firstCell.Column
    End If

    ' Mo rong bien neu co o gop cham mep duoi hoac mep phai
    For c = fCol To lCol
        If ws.Cells(lRow, c).MergeCells Then
            Set ma = ws.Cells(lRow, c).MergeArea
            If ma.Row + ma.Rows.Count - 1 > lRow Then lRow = ma.Row + ma.Rows.Count - 1
            If ma.Column + ma.Columns.Count - 1 > lCol Then lCol = ma.Column + ma.Columns.Count - 1
        End If
    Next c
    For r = fRow To lRow
        If ws.Cells(r, lCol).MergeCells Then
            Set ma = ws.Cells(r, lCol).MergeArea
            If ma.Column + ma.Columns.Count - 1 > lCol Then lCol = ma.Column + ma.Columns.Count - 1
        End If
    Next r

    GetRealUsedBounds = True
End Function

Private Function CreatePrintCopySheet(ByVal srcWs As Worksheet) As Worksheet
    Dim wb As Workbook
    Dim newWs As Worksheet
    Dim baseName As String
    Dim tryName As String
    Dim idx As Long

    Set wb = srcWs.Parent
    srcWs.Copy After:=srcWs
    Set newWs = wb.Worksheets(srcWs.Index + 1)

    baseName = Left$(srcWs.Name, 24) & "_InAn"
    tryName = baseName
    idx = 1

    Do While SheetExists(wb, tryName)
        idx = idx + 1
        tryName = Left$(srcWs.Name, 21) & "_InAn" & idx
    Loop

    newWs.Name = tryName
    Set CreatePrintCopySheet = newWs
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal shName As String) As Boolean
    Dim sh As Object
    On Error Resume Next
    Set sh = wb.Sheets(shName)
    SheetExists = Not (sh Is Nothing)
    On Error GoTo 0
End Function

Private Function GetOrCreateTempSheet(ByVal wb As Workbook) As Worksheet
    Dim tmpName As String
    Dim prevAct As Object

    tmpName = "_RinFix_MeasureTmp"
    On Error Resume Next
    Set GetOrCreateTempSheet = wb.Worksheets(tmpName)
    On Error GoTo 0

    If GetOrCreateTempSheet Is Nothing Then
        Set prevAct = wb.ActiveSheet
        Set GetOrCreateTempSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        GetOrCreateTempSheet.Name = tmpName
        GetOrCreateTempSheet.Visible = xlSheetVeryHidden
        If Not prevAct Is Nothing Then
            On Error Resume Next
            prevAct.Activate
            On Error GoTo 0
        End If
    End If
End Function

Private Sub CleanupTempSheet(ByVal wb As Workbook)
    Dim prevAlerts As Boolean
    On Error Resume Next
    If wb Is Nothing Then Exit Sub
    prevAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    wb.Worksheets("_RinFix_MeasureTmp").Delete
    Application.DisplayAlerts = prevAlerts
    On Error GoTo 0
End Sub

Private Function GetCellTextSafe(ByVal c As Range) As String
    On Error GoTo ErrSafe
    If IsError(c.Value) Then
        GetCellTextSafe = ""
    ElseIf IsEmpty(c.Value) Then
        GetCellTextSafe = ""
    Else
        GetCellTextSafe = CStr(c.Value)
    End If
    Exit Function
ErrSafe:
    GetCellTextSafe = ""
End Function

Private Sub BeginFastMode()
    On Error Resume Next
    If Not mFastModeActive Then
        mPrevScreen = Application.ScreenUpdating
        mPrevEvents = Application.EnableEvents
        mPrevCalc = Application.Calculation
        If mPrevCalc = 0 Then mPrevCalc = xlCalculationAutomatic
        mFastModeActive = True
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo 0
End Sub

Private Sub EndFastMode()
    On Error Resume Next
    Application.StatusBar = False
    If mFastModeActive Then
        If mPrevCalc = 0 Then mPrevCalc = xlCalculationAutomatic
        Application.Calculation = mPrevCalc
        Application.EnableEvents = mPrevEvents
        Application.ScreenUpdating = mPrevScreen
        mFastModeActive = False
    Else
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
    On Error GoTo 0
End Sub


' ==============================================================================
' PHAN 7: DONG CO DANH SO TRANG IN EXCEL, CAP NHAT & TIEN ICH CHONG TYPE MISMATCH
' ==============================================================================

Private Function ApplyExcelPageNumbersCore(ByVal activeWs As Worksheet, ByVal isTop As Boolean, _
                                           ByVal alignIdx As Long, ByVal fmtIdx As Long, _
                                           ByVal fontSizePt As Long, ByVal hideFirstPage As Boolean, _
                                           ByVal allSheets As Boolean, ByVal startAtNum As Long) As Long
    Dim wb As Workbook
    Dim sh As Worksheet
    Dim targetSheets As New Collection
    Dim fmtCode As String
    Dim pageExpr As String
    Dim countDone As Long

    Set wb = activeWs.Parent
    If allSheets Then
        For Each sh In wb.Worksheets
            If sh.Visible = xlSheetVisible Then targetSheets.Add sh
        Next sh
    Else
        targetSheets.Add activeWs
    End If

    Select Case fmtIdx
        Case 1: pageExpr = "Trang &P"
        Case 2: pageExpr = "Trang &P / &N"
        Case 3: pageExpr = "- &P -"
        Case Else: pageExpr = "&P"
    End Select
    fmtCode = "&""Times New Roman,Regular""&" & CStr(fontSizePt) & pageExpr

    On Error Resume Next
    Application.PrintCommunication = False
    countDone = 0
    For Each sh In targetSheets
        With sh.PageSetup
            .DifferentFirstPageHeaderFooter = hideFirstPage
            If startAtNum > 1 Then
                .FirstPageNumber = startAtNum
            Else
                .FirstPageNumber = XL_AUTOMATIC_VAL
            End If

            If isTop Then
                .LeftHeader = ""
                .CenterHeader = ""
                .RightHeader = ""
                Select Case alignIdx
                    Case 0: .LeftHeader = fmtCode
                    Case 2: .RightHeader = fmtCode
                    Case Else: .CenterHeader = fmtCode
                End Select
                If hideFirstPage Then
                    .FirstPage.LeftHeader.Text = ""
                    .FirstPage.CenterHeader.Text = ""
                    .FirstPage.RightHeader.Text = ""
                End If
            Else
                .LeftFooter = ""
                .CenterFooter = ""
                .RightFooter = ""
                Select Case alignIdx
                    Case 0: .LeftFooter = fmtCode
                    Case 2: .RightFooter = fmtCode
                    Case Else: .CenterFooter = fmtCode
                End Select
                If hideFirstPage Then
                    .FirstPage.LeftFooter.Text = ""
                    .FirstPage.CenterFooter.Text = ""
                    .FirstPage.RightFooter.Text = ""
                End If
            End If
        End With
        countDone = countDone + 1
    Next sh
    Application.PrintCommunication = True
    On Error GoTo 0

    ApplyExcelPageNumbersCore = countDone
End Function

Private Function ClearExcelPageNumbersCore(ByVal activeWs As Worksheet, ByVal allSheets As Boolean) As Long
    Dim wb As Workbook
    Dim sh As Worksheet
    Dim targetSheets As New Collection
    Dim countDone As Long

    Set wb = activeWs.Parent
    If allSheets Then
        For Each sh In wb.Worksheets
            If sh.Visible = xlSheetVisible Then targetSheets.Add sh
        Next sh
    Else
        targetSheets.Add activeWs
    End If

    On Error Resume Next
    Application.PrintCommunication = False
    countDone = 0
    For Each sh In targetSheets
        With sh.PageSetup
            .LeftHeader = ""
            .CenterHeader = ""
            .RightHeader = ""
            .LeftFooter = ""
            .CenterFooter = ""
            .RightFooter = ""
            .FirstPage.LeftHeader.Text = ""
            .FirstPage.CenterHeader.Text = ""
            .FirstPage.RightHeader.Text = ""
            .FirstPage.LeftFooter.Text = ""
            .FirstPage.CenterFooter.Text = ""
            .FirstPage.RightFooter.Text = ""
        End With
        countDone = countDone + 1
    Next sh
    Application.PrintCommunication = True
    On Error GoTo 0

    ClearExcelPageNumbersCore = countDone
End Function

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
                          Optional ByVal title As String = "RinExcel Fix") As Long
    On Error GoTo FallbackMsg
    MsgBoxUni = MessageBoxW(GetActiveWindow(), StrPtr(prompt), StrPtr(title), buttons)
    Exit Function
FallbackMsg:
    MsgBoxUni = MsgBox(prompt, buttons, title)
End Function

