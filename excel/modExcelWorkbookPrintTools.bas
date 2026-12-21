Attribute VB_Name = "modExcelWorkbookPrintTools"
Option Explicit

' ==============================================================================
' RinExcel Fix v3.1.1 - Trang In, WorkBooks, Office Setup & Don Macro (.XLSM)
'   - 100% Native Multi-Line VBA (0 tep .ps1 roi, 0 dong nen dau hai cham)
' ==============================================================================

Public gPageOrientIdx As Long
Public gPageMarginIdx As Long
Public gShowOnHomeTab As Boolean
Public gHomeTabLoaded As Boolean

Private mHasPrintSnapshot As Boolean
Private mSnapSheetName As String
Private mSnapOrient As Long
Private mSnapLeft As Double
Private mSnapRight As Double
Private mSnapTop As Double
Private mSnapBottom As Double
Private mSnapFitWide As Variant
Private mSnapFitTall As Variant
Private mSnapZoom As Variant
Private mAutoSaveIntervalMin As Long
Private mNextAutoSaveTime As Date
Private mAutoSaveEnabled As Boolean

Public Sub Ribbon_HomeGroupGetVisible(control As IRibbonControl, ByRef returnedVal As Variant)
    EnsureHomeTabSettingLoaded
    returnedVal = gShowOnHomeTab
End Sub

Public Sub Ribbon_ShowOnHomeGetPressed(control As IRibbonControl, ByRef returnedVal As Variant)
    EnsureHomeTabSettingLoaded
    returnedVal = gShowOnHomeTab
End Sub

Public Sub Ribbon_ShowOnHomeAction(control As IRibbonControl, pressed As Boolean)
    SetShowOnHomeTab pressed
End Sub

Public Sub Ribbon_OrientGetSelected(control As IRibbonControl, ByRef returnedVal As Variant)
    EnsureHomeTabSettingLoaded
    returnedVal = gPageOrientIdx
End Sub

Public Sub Ribbon_OrientOnAction(control As IRibbonControl, id As String, index As Integer)
    SetPageOrientIndex CLng(index)
End Sub

Public Sub Ribbon_MarginGetSelected(control As IRibbonControl, ByRef returnedVal As Variant)
    EnsureHomeTabSettingLoaded
    returnedVal = gPageMarginIdx
End Sub

Public Sub Ribbon_MarginOnAction(control As IRibbonControl, id As String, index As Integer)
    SetPageMarginIndex CLng(index)
End Sub

Public Sub Ribbon_NormalizePage(control As IRibbonControl)
    ExcelPrint_NormalizePage
End Sub

Public Sub Ribbon_UndoNormalize(control As IRibbonControl)
    ExcelPrint_UndoNormalize
End Sub

Public Sub Ribbon_SaveCloseActive(control As IRibbonControl)
    ExcelWb_SaveAndCloseActive
End Sub

Public Sub Ribbon_SaveCloseAll(control As IRibbonControl)
    ExcelWb_SaveAndCloseAll
End Sub

Public Sub Ribbon_AutoSave5(control As IRibbonControl)
    ExcelWb_AutoSave5Min
End Sub

Public Sub Ribbon_AutoSave10(control As IRibbonControl)
    ExcelWb_AutoSave10Min
End Sub

Public Sub Ribbon_AutoSaveOff(control As IRibbonControl)
    ExcelWb_AutoSaveOff
End Sub

Public Sub Ribbon_CleanStyles(control As IRibbonControl)
    ExcelWb_CleanStubbornStyles
End Sub

Public Sub Ribbon_HideSheet(control As IRibbonControl)
    ExcelWb_HideActiveSheet
End Sub

Public Sub Ribbon_VeryHideSheet(control As IRibbonControl)
    ExcelWb_VeryHideActiveSheet
End Sub

Public Sub Ribbon_UnhideSheets(control As IRibbonControl)
    ExcelWb_UnhideAllSheets
End Sub

Public Sub Ribbon_CleanBrokenNames(control As IRibbonControl)
    ExcelWb_CleanBrokenNames
End Sub

Public Sub Ribbon_CleanHiddenNames(control As IRibbonControl)
    ExcelWb_CleanHiddenNames
End Sub

Public Sub Ribbon_PrintSel(control As IRibbonControl)
    ExcelPrint_Selection
End Sub

Public Sub Ribbon_PageSetupDlg(control As IRibbonControl)
    ExcelPrint_PageSetupDialog
End Sub

Public Sub Ribbon_PrintAll(control As IRibbonControl)
    ExcelPrint_AllPages
End Sub

Public Sub Ribbon_PrintOdd(control As IRibbonControl)
    ExcelPrint_OddPages
End Sub

Public Sub Ribbon_PrintEven(control As IRibbonControl)
    ExcelPrint_EvenPages
End Sub

Public Sub Ribbon_ExportPdf(control As IRibbonControl)
    ExcelPrint_ExportPDF
End Sub

Public Sub Ribbon_DeepCleanXlsm(control As IRibbonControl)
    ExcelSys_DeepCleanXlsmToXlsx
End Sub

Public Sub Ribbon_ExOfficeSetup(control As IRibbonControl)
    ExcelSys_AutoSetupOfficeAll
End Sub

Public Sub EnsureHomeTabSettingLoaded()
    Dim savedVal As String
    If gHomeTabLoaded Then
        Exit Sub
    End If
    On Error Resume Next
    savedVal = GetSetting("RinFix", "Excel", "ShowOnHomeTab", "1")
    gShowOnHomeTab = (savedVal <> "0")
    gPageOrientIdx = CLng(Val(GetSetting("RinFix", "Excel", "PageOrientIdx", "0")))
    gPageMarginIdx = CLng(Val(GetSetting("RinFix", "Excel", "PageMarginIdx", "0")))
    gHomeTabLoaded = True
    On Error GoTo 0
End Sub

Public Sub SetShowOnHomeTab(ByVal isVisible As Boolean)
    gShowOnHomeTab = isVisible
    gHomeTabLoaded = True
    On Error Resume Next
    SaveSetting "RinFix", "Excel", "ShowOnHomeTab", IIf(isVisible, "1", "0")
    If Not gRibbon Is Nothing Then
        gRibbon.InvalidateControl "grpRinFixOnHome"
        gRibbon.InvalidateControl "chkShowOnHome"
    End If
    On Error GoTo 0
End Sub

Public Sub SetPageOrientIndex(ByVal idx As Long)
    gPageOrientIdx = idx
    On Error Resume Next
    SaveSetting "RinFix", "Excel", "PageOrientIdx", CStr(idx)
    On Error GoTo 0
End Sub

Public Sub SetPageMarginIndex(ByVal idx As Long)
    gPageMarginIdx = idx
    On Error Resume Next
    SaveSetting "RinFix", "Excel", "PageMarginIdx", CStr(idx)
    On Error GoTo 0
End Sub

Public Sub ExcelPrint_NormalizePage()
    Dim ws As Worksheet
    Dim ur As Range
    Dim orientVal As Long
    Dim mLeft As Double
    Dim mRight As Double
    Dim mTop As Double
    Dim mBottom As Double

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    EnsureHomeTabSettingLoaded

    On Error Resume Next
    With ws.PageSetup
        mSnapSheetName = ws.Name
        mSnapOrient = .Orientation
        mSnapLeft = .LeftMargin
        mSnapRight = .RightMargin
        mSnapTop = .TopMargin
        mSnapBottom = .BottomMargin
        mSnapFitWide = .FitToPagesWide
        mSnapFitTall = .FitToPagesTall
        mSnapZoom = .Zoom
        mHasPrintSnapshot = True
    End With
    On Error GoTo 0

    Set ur = ws.UsedRange
    If gPageOrientIdx = 1 Then
        orientVal = 1
    ElseIf gPageOrientIdx = 2 Then
        orientVal = 2
    Else
        If ur.Width > 540# Then
            orientVal = 2
        Else
            orientVal = 1
        End If
    End If

    Select Case gPageMarginIdx
        Case 1
            mLeft = 2#
            mRight = 2#
            mTop = 2#
            mBottom = 2#
        Case 2
            mLeft = 3#
            mRight = 2#
            mTop = 2#
            mBottom = 2#
        Case Else
            mLeft = 1#
            mRight = 1#
            mTop = 1#
            mBottom = 1#
    End Select

    On Error GoTo ErrNorm
    Application.ScreenUpdating = False
    On Error Resume Next
    Application.PrintCommunication = False
    With ws.PageSetup
        .PaperSize = 9
        .Orientation = orientVal
        .LeftMargin = Application.CentimetersToPoints(mLeft)
        .RightMargin = Application.CentimetersToPoints(mRight)
        .TopMargin = Application.CentimetersToPoints(mTop)
        .BottomMargin = Application.CentimetersToPoints(mBottom)
        .HeaderMargin = Application.CentimetersToPoints(0.6)
        .FooterMargin = Application.CentimetersToPoints(0.6)
        .CenterHorizontally = True
        .CenterVertically = False
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Application.PrintCommunication = True
    ActiveWindow.View = xlPageBreakPreview
    On Error GoTo 0
    Application.ScreenUpdating = True

    MsgBoxUni _
        Unesc("\u0110\u00E3 chu\u1EA9n h\u00F3a trang in A4 cho sheet '") & ws.Name & "'!" & vbCrLf & _
        Unesc("\u2022 H\u01B0\u1EDBng gi\u1EA5y: ") & IIf(orientVal = 2, Unesc("Ngang (Landscape)"), Unesc("D\u1ECDc (Portrait)")) & vbCrLf & _
        Unesc("\u2022 L\u1EC1 gi\u1EA5y (T-P-Tr-D): ") & CStr(mLeft) & "-" & CStr(mRight) & "-" & CStr(mTop) & "-" & CStr(mBottom) & " cm." & vbCrLf & _
        Unesc("\u2022 M\u1EB9o: B\u1EA5m 'Ho\u00E0n t\u00E1c' ngay c\u1EA1nh \u0111\u1EC3 kh\u00F4i ph\u1EE5c thi\u1EBFt l\u1EADp trang in c\u0169!"), _
        64, Unesc("RinExcel Fix - Chu\u1EA9n H\u00F3a Trang In")
    Exit Sub

ErrNorm:
    On Error Resume Next
    Application.PrintCommunication = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi chu\u1EA9n h\u00F3a trang in: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelPrint_UndoNormalize()
    Dim ws As Worksheet
    If Not mHasPrintSnapshot Or ActiveWorkbook Is Nothing Then
        MsgBoxUni Unesc("Ch\u01B0a c\u00F3 l\u1ECBch s\u1EED Chu\u1EA9n H\u00F3a Trang In n\u00E0o \u0111\u1EC3 ho\u00E0n t\u00E1c!"), 48, APP_NAME
        Exit Sub
    End If

    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(mSnapSheetName)
    If ws Is Nothing Then
        Set ws = ActiveSheet
    End If
    Application.PrintCommunication = False
    With ws.PageSetup
        .Orientation = mSnapOrient
        .LeftMargin = mSnapLeft
        .RightMargin = mSnapRight
        .TopMargin = mSnapTop
        .BottomMargin = mSnapBottom
        If IsNumeric(mSnapZoom) Then
            .Zoom = mSnapZoom
        Else
            .Zoom = False
            .FitToPagesWide = mSnapFitWide
            .FitToPagesTall = mSnapFitTall
        End If
    End With
    Application.PrintCommunication = True
    mHasPrintSnapshot = False
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 kh\u00F4i ph\u1EE5c thi\u1EBFt l\u1EADp trang in tr\u01B0\u1EDBc \u0111\u00F3 cho sheet '") & ws.Name & "'!", 64, APP_NAME
End Sub

Public Sub ExcelWb_SaveAndCloseActive()
    Dim wb As Workbook
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    On Error GoTo ErrSC
    If Len(wb.Path) > 0 Then
        wb.Save
        wb.Close SaveChanges:=False
    Else
        wb.Close SaveChanges:=True
    End If
    Exit Sub
ErrSC:
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 l\u01B0u v\u00E0 \u0111\u00F3ng t\u1EC7p: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelWb_SaveAndCloseAll()
    Dim wb As Workbook
    Dim i As Long
    If Workbooks.Count = 0 Then
        Exit Sub
    End If
    If MsgBoxUni(Unesc("L\u01B0u v\u00E0 \u0111\u00F3ng T\u1EA4T C\u1EA2 c\u00E1c t\u1EC7p Excel \u0111ang m\u1EDF?"), 36, APP_NAME) <> 6 Then
        Exit Sub
    End If
    On Error Resume Next
    For i = Workbooks.Count To 1 Step -1
        Set wb = Workbooks(i)
        If Not wb.IsAddin Then
            If Len(wb.Path) > 0 And Not wb.ReadOnly Then
                wb.Save
            End If
            wb.Close SaveChanges:=False
        End If
    Next i
    On Error GoTo 0
End Sub

Public Sub ExcelWb_AutoSave5Min()
    StartAutoSaveTimer 5
End Sub

Public Sub ExcelWb_AutoSave10Min()
    StartAutoSaveTimer 10
End Sub

Public Sub ExcelWb_AutoSaveOff()
    StopAutoSaveTimer
    MsgBoxUni Unesc("\u0110\u00E3 T\u1EAET ch\u1EBF \u0111\u1ED9 T\u1EF1 \u0111\u1ED9ng l\u01B0u b\u1EA3ng t\u00EDnh \u0111\u1ECBnh k\u1EF3."), 64, APP_NAME
End Sub

Private Sub StartAutoSaveTimer(ByVal minutesVal As Long)
    StopAutoSaveTimer
    mAutoSaveIntervalMin = minutesVal
    mAutoSaveEnabled = True
    mNextAutoSaveTime = Now + TimeSerial(0, minutesVal, 0)
    On Error Resume Next
    Application.OnTime EarliestTime:=mNextAutoSaveTime, _
        Procedure:="'" & ThisWorkbook.Name & "'!ExcelWb_AutoSaveTick", Schedule:=True
    On Error GoTo 0
    MsgBoxUni _
        Unesc("\u0110\u00E3 B\u1EACT T\u1EF1 \u0111\u1ED9ng l\u01B0u b\u1EA3ng t\u00EDnh m\u1ED7i ") & minutesVal & _
        Unesc(" ph\u00FAt (ch\u1EC9 t\u1EF1 l\u01B0u c\u00E1c t\u1EC7p \u0111\u00E3 t\u1EEBng l\u01B0u tr\u00EAn m\u00E1y)."), 64, APP_NAME
End Sub

Public Sub StopAutoSaveTimer()
    On Error Resume Next
    If mAutoSaveEnabled And mNextAutoSaveTime > 0 Then
        Application.OnTime EarliestTime:=mNextAutoSaveTime, _
            Procedure:="'" & ThisWorkbook.Name & "'!ExcelWb_AutoSaveTick", Schedule:=False
    End If
    mAutoSaveEnabled = False
    On Error GoTo 0
End Sub

Public Sub ExcelWb_AutoSaveTick()
    Dim wb As Workbook
    If Not mAutoSaveEnabled Then
        Exit Sub
    End If
    On Error Resume Next
    For Each wb In Workbooks
        If Not wb.IsAddin And Not wb.ReadOnly And Len(wb.Path) > 0 And Not wb.Saved Then
            wb.Save
        End If
    Next wb
    mNextAutoSaveTime = Now + TimeSerial(0, mAutoSaveIntervalMin, 0)
    Application.OnTime EarliestTime:=mNextAutoSaveTime, _
        Procedure:="'" & ThisWorkbook.Name & "'!ExcelWb_AutoSaveTick", Schedule:=True
    On Error GoTo 0
End Sub

Public Sub ExcelWb_CleanStubbornStyles()
    Dim wb As Workbook
    Dim st As Style
    Dim delCnt As Long
    Dim i As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    If MsgBoxUni( _
        Unesc("X\u00F3a to\u00E0n b\u1ED9 c\u00E1c Style t\u00F9y bi\u1EBFn th\u1EEBa trong t\u1EC7p hi\u1EC7n t\u1EA1i?") & vbCrLf & _
        Unesc("(Gi\u1EEF nguy\u00EAn 100% Style chu\u1EA9n c\u1EE7a Excel)"), 36, APP_NAME) <> 6 Then
        Exit Sub
    End If

    On Error Resume Next
    Application.ScreenUpdating = False
    delCnt = 0
    For i = wb.Styles.Count To 1 Step -1
        Set st = wb.Styles(i)
        If Not st.BuiltIn Then
            st.Locked = False
            st.Delete
            If Err.Number = 0 Then
                delCnt = delCnt + 1
            End If
            Err.Clear
        End If
    Next i
    Application.ScreenUpdating = True
    On Error GoTo 0
    MsgBoxUni _
        Unesc("\u0110\u00E3 x\u00F3a s\u1EA1ch ") & delCnt & _
        Unesc(" Style th\u1EEBa c\u1EE9ng \u0111\u1EA7u! B\u1EA5m Ctrl + S \u0111\u1EC3 l\u01B0u gi\u1EA3m dung l\u01B0\u1EE3ng."), 64, APP_NAME
End Sub

Public Sub ExcelWb_HideActiveSheet()
    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then
        Exit Sub
    End If
    If CountVisibleSheets(ActiveWorkbook) <= 1 Then
        MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 \u1EA9n v\u00EC \u0111\u00E2y l\u00E0 trang t\u00EDnh hi\u1EC3n th\u1ECB duy nh\u1EA5t c\u00F2n l\u1EA1i!"), 48, APP_NAME
        Exit Sub
    End If
    On Error Resume Next
    ActiveSheet.Visible = 0
    On Error GoTo 0
End Sub

Public Sub ExcelWb_VeryHideActiveSheet()
    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then
        Exit Sub
    End If
    If CountVisibleSheets(ActiveWorkbook) <= 1 Then
        MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 \u1EA9n s\u00E2u v\u00EC \u0111\u00E2y l\u00E0 trang t\u00EDnh hi\u1EC3n th\u1ECB duy nh\u1EA5t c\u00F2n l\u1EA1i!"), 48, APP_NAME
        Exit Sub
    End If
    On Error Resume Next
    ActiveSheet.Visible = xlSheetVeryHidden
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 \u1EA9n s\u00E2u (VeryHidden) trang t\u00EDnh! D\u00F9ng 'Hi\u1EC7n t\u1EA5t c\u1EA3 Sheet' \u0111\u1EC3 m\u1EDF l\u1EA1i."), 64, APP_NAME
End Sub

Public Sub ExcelWb_UnhideAllSheets()
    Dim sh As Object
    Dim cnt As Long
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    cnt = 0
    For Each sh In ActiveWorkbook.Sheets
        If sh.Visible <> xlSheetVisible Then
            sh.Visible = xlSheetVisible
            cnt = cnt + 1
        End If
    Next sh
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 hi\u1EC7n l\u1EA1i to\u00E0n b\u1ED9 ") & cnt & Unesc(" trang t\u00EDnh b\u1ECB \u1EA9n (k\u1EC3 c\u1EA3 VeryHidden)!"), 64, APP_NAME
End Sub

Private Function CountVisibleSheets(ByVal wb As Workbook) As Long
    Dim sh As Object
    Dim cnt As Long
    cnt = 0
    For Each sh In wb.Sheets
        If sh.Visible = xlSheetVisible Then
            cnt = cnt + 1
        End If
    Next sh
    CountVisibleSheets = cnt
End Function

Public Sub ExcelWb_CleanBrokenNames()
    Dim wb As Workbook
    Dim nm As Name
    Dim delCnt As Long
    Dim i As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    On Error Resume Next
    delCnt = 0
    For i = wb.Names.Count To 1 Step -1
        Set nm = wb.Names(i)
        If InStr(1, CStr(nm.RefersTo), "#REF!", vbTextCompare) > 0 Or _
           InStr(1, CStr(nm.RefersTo), "#NAME?", vbTextCompare) > 0 Then
            nm.Delete
            If Err.Number = 0 Then
                delCnt = delCnt + 1
            End If
            Err.Clear
        End If
    Next i
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 x\u00F3a s\u1EA1ch ") & delCnt & Unesc(" Name l\u1ED7i (#REF! / #NAME?) trong Workbook!"), 64, APP_NAME
End Sub

Public Sub ExcelWb_CleanHiddenNames()
    Dim wb As Workbook
    Dim nm As Name
    Dim delCnt As Long
    Dim i As Long

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    If MsgBoxUni(Unesc("X\u00F3a to\u00E0n b\u1ED9 c\u00E1c Defined Names b\u1ECB \u1EA9n trong Workbook hi\u1EC7n t\u1EA1i?"), 36, APP_NAME) <> 6 Then
        Exit Sub
    End If
    On Error Resume Next
    delCnt = 0
    For i = wb.Names.Count To 1 Step -1
        Set nm = wb.Names(i)
        If Not nm.Visible And Left$(nm.Name, 4) <> "_xln" Then
            nm.Delete
            If Err.Number = 0 Then
                delCnt = delCnt + 1
            End If
            Err.Clear
        End If
    Next i
    On Error GoTo 0
    MsgBoxUni Unesc("\u0110\u00E3 x\u00F3a s\u1EA1ch ") & delCnt & Unesc(" Name \u1EA9n r\u00E1c!"), 64, APP_NAME
End Sub

Public Sub ExcelPrint_Selection()
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf Selection Is Range Then
        Exit Sub
    End If
    On Error GoTo ErrPrt
    Selection.PrintOut Copies:=1, Collate:=True
    Exit Sub
ErrPrt:
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 in v\u00F9ng ch\u1ECDn: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelPrint_PageSetupDialog()
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    Application.Dialogs(7).Show
    On Error GoTo 0
End Sub

Public Sub ExcelPrint_AllPages()
    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    On Error GoTo ErrPrt
    ActiveSheet.PrintOut Copies:=1, Collate:=True
    Exit Sub
ErrPrt:
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 in trang t\u00EDnh: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelPrint_OddPages()
    PrintParityPages True
End Sub

Public Sub ExcelPrint_EvenPages()
    PrintParityPages False
End Sub

Private Sub PrintParityPages(ByVal oddOnly As Boolean)
    Dim ws As Worksheet
    Dim totalPages As Long
    Dim p As Long
    Dim startP As Long
    Dim printedCnt As Long
    Dim labelParity As String

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet

    On Error GoTo ErrPar
    totalPages = Application.ExecuteExcel4Macro("GET.DOCUMENT(50)")
    If totalPages < 1 Then
        totalPages = 1
    End If
    If oddOnly Then
        startP = 1
        labelParity = Unesc("L\u1EBA (1, 3, 5...)")
    Else
        startP = 2
        labelParity = Unesc("CH\u1EB4N (2, 4, 6...)")
    End If

    If startP > totalPages Then
        MsgBoxUni Unesc("Trang t\u00EDnh ch\u1EC9 c\u00F3 ") & totalPages & Unesc(" trang n\u00EAn kh\u00F4ng c\u00F3 trang ch\u1EB5n!"), 48, APP_NAME
        Exit Sub
    End If
    If MsgBoxUni( _
        Unesc("In c\u00E1c trang ") & labelParity & Unesc(" trong t\u1ED5ng s\u1ED1 ") & totalPages & Unesc(" trang?"), _
        36, APP_NAME) <> 6 Then
        Exit Sub
    End If

    printedCnt = 0
    For p = startP To totalPages Step 2
        ws.PrintOut From:=p, To:=p, Copies:=1, Collate:=True
        printedCnt = printedCnt + 1
    Next p
    MsgBoxUni Unesc("\u0110\u00E3 g\u1EEDi l\u1EC7nh in ") & printedCnt & Unesc(" trang t\u1EDBi m\u00E1y in m\u1EB7c \u0111\u1ECBnh!"), 64, APP_NAME
    Exit Sub

ErrPar:
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi in trang ch\u1EB5n/l\u1EBB: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelPrint_ExportPDF()
    Dim ws As Worksheet
    Dim outPath As Variant

    If ActiveWorkbook Is Nothing Then
        Exit Sub
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Exit Sub
    End If
    Set ws = ActiveSheet
    outPath = Application.GetSaveAsFilename( _
        InitialFileName:=ws.Name & ".pdf", _
        FileFilter:="PDF Files (*.pdf), *.pdf", _
        Title:="Xuat PDF - RinExcel Fix")
    If VarType(outPath) = vbBoolean Then
        Exit Sub
    End If

    On Error GoTo ErrPdf
    ws.ExportAsFixedFormat Type:=0, Filename:=CStr(outPath), Quality:=0, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    Exit Sub

ErrPdf:
    MsgBoxUni Unesc("Kh\u00F4ng th\u1EC3 xu\u1EA5t PDF: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub ExcelSys_AutoSetupOfficeAll()
    Dim ans As Long
    Dim regOk As Long
    Dim wordOk As Boolean
    Dim wordMsg As String

    ans = MsgBoxUni( _
        Unesc("T\u1EF0 \u0110\u1ED8NG THI\u1EBET L\u1EACP CHU\u1EA8N CHO MICROSOFT OFFICE (\u00C1p tr\u1EF1c ti\u1EBFp trong Add-in):") & vbCrLf & vbCrLf & _
        Unesc("\u2022 Excel: Font m\u1EB7c \u0111\u1ECBnh Times New Roman c\u1EE1 14.") & vbCrLf & _
        Unesc("\u2022 Word: Kh\u1ED5 A4, Times New Roman 14, gi\u00E3n d\u00F2ng 1.15, l\u1EC1 3-2-2-2 cm, t\u1EAFt g\u1EA1ch ch\u00E2n \u0111\u1ECF.") & vbCrLf & _
        Unesc("\u2022 PowerPoint: T\u1EAFt ki\u1EC3m tra ch\u00EDnh t\u1EA3 (Spell / Grammar check).") & vbCrLf & _
        Unesc("\u2022 T\u1EAFt Protected View & t\u1EAFt Start Screen khi m\u1EDF (Word / Excel / PowerPoint).") & vbCrLf & vbCrLf & _
        Unesc("B\u1EA1n c\u00F3 mu\u1ED1n \u00E1p d\u1EE5ng ngay b\u00E2y gi\u1EDD kh\u00F4ng?"), _
        36, Unesc("RinExcel Fix - Thi\u1EBFt L\u1EADp H\u1EC7 Th\u1ED1ng Office"))
    If ans <> 6 Then
        Exit Sub
    End If

    On Error GoTo ErrExSetup
    Application.ScreenUpdating = False
    On Error Resume Next
    Application.StandardFont = "Times New Roman"
    Application.StandardFontSize = 14
    On Error GoTo ErrExSetup

    regOk = ExApplyOfficeRegistryDefaults()
    wordOk = ExApplyWordNormalDefaults()
    If wordOk Then
        wordMsg = Unesc("\u0110\u00E3 c\u1EADp nh\u1EADt A4, Times 14, 1.15, l\u1EC1 3-2-2-2 cm & t\u1EAFt g\u1EA1ch ch\u00E2n \u0111\u1ECF.")
    Else
        wordMsg = Unesc("B\u1ECF qua (Word \u0111ang b\u1EADn \u2014 c\u00F3 th\u1EC3 b\u1EA5m tr\u1EF1c ti\u1EBFp trong Word).")
    End If

    Application.ScreenUpdating = True
    MsgBoxUni _
        Unesc("\u0110\u00C3 THI\u1EBET L\u1EACP CHU\u1EA8N MICROSOFT OFFICE TH\u00C0NH C\u00D4NG!") & vbCrLf & vbCrLf & _
        Unesc("\u2022 Excel: Font m\u1EB7c \u0111\u1ECBnh Times New Roman c\u1EE1 14 (\u00E1p d\u1EE5ng sau khi m\u1EDF l\u1EA1i Excel).") & vbCrLf & _
        Unesc("\u2022 Registry Office (") & regOk & Unesc(" m\u1EE5c): T\u1EAFt Protected View, Start Screen & ch\u00EDnh t\u1EA3 PPT.") & vbCrLf & _
        Unesc("\u2022 Word Normal.dotm: ") & wordMsg, _
        64, Unesc("RinExcel Fix - Ho\u00E0n T\u1EA5t Thi\u1EBFt L\u1EADp Office")
    Exit Sub

ErrExSetup:
    Application.ScreenUpdating = True
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi thi\u1EBFt l\u1EADp chu\u1EA9n Office: ") & Err.Description, 48, APP_NAME
End Sub

Private Function ExApplyOfficeRegistryDefaults() As Long
    Dim sh As Object
    Dim vers As Variant
    Dim v As Variant
    Dim apps As Variant
    Dim a As Variant
    Dim baseKey As String
    Dim cnt As Long

    Set sh = CreateObject("WScript.Shell")
    vers = Array("16.0", "15.0", "14.0")
    apps = Array("Word", "Excel", "PowerPoint")
    cnt = 0

    On Error Resume Next
    For Each v In vers
        baseKey = "HKCU\Software\Microsoft\Office\" & CStr(v) & "\"
        sh.RegWrite baseKey & "Common\General\DisableBootToOfficeStart", 1, "REG_DWORD"
        If Err.Number = 0 Then
            cnt = cnt + 1
        Else
            Err.Clear
        End If

        For Each a In apps
            sh.RegWrite baseKey & CStr(a) & "\Security\ProtectedView\DisableInternetFilesInPV", 1, "REG_DWORD"
            sh.RegWrite baseKey & CStr(a) & "\Security\ProtectedView\DisableAttachmentsInPV", 1, "REG_DWORD"
            sh.RegWrite baseKey & CStr(a) & "\Security\ProtectedView\DisableUnsafeLocationsInPV", 1, "REG_DWORD"
            If Err.Number = 0 Then
                cnt = cnt + 1
            Else
                Err.Clear
            End If
        Next a

        sh.RegWrite baseKey & "Excel\Options\Font", "Times New Roman,14", "REG_SZ"
        If Err.Number = 0 Then
            cnt = cnt + 1
        Else
            Err.Clear
        End If

        sh.RegWrite baseKey & "PowerPoint\Options\SpellCheckAsYouType", 0, "REG_DWORD"
        sh.RegWrite baseKey & "PowerPoint\Options\HideSpellingErrors", 1, "REG_DWORD"
        If Err.Number = 0 Then
            cnt = cnt + 1
        Else
            Err.Clear
        End If
    Next v
    On Error GoTo 0
    ExApplyOfficeRegistryDefaults = cnt
End Function

Private Function ExApplyWordNormalDefaults() As Boolean
    Dim wdApp As Object
    Dim ntDoc As Object

    On Error GoTo ErrWd
    Set wdApp = CreateObject("Word.Application")
    If wdApp Is Nothing Then
        Exit Function
    End If
    wdApp.Visible = False
    wdApp.DisplayAlerts = 0
    wdApp.Options.CheckSpellingAsYouType = False
    wdApp.Options.CheckGrammarAsYouType = False
    wdApp.Options.CheckGrammarWithSpelling = False

    Set ntDoc = wdApp.NormalTemplate.OpenAsDocument
    If Not ntDoc Is Nothing Then
        With ntDoc.PageSetup
            .PageWidth = wdApp.CentimetersToPoints(21#)
            .PageHeight = wdApp.CentimetersToPoints(29.7)
            .LeftMargin = wdApp.CentimetersToPoints(3#)
            .RightMargin = wdApp.CentimetersToPoints(2#)
            .TopMargin = wdApp.CentimetersToPoints(2#)
            .BottomMargin = wdApp.CentimetersToPoints(2#)
        End With
        With ntDoc.Styles("Normal")
            .Font.Name = "Times New Roman"
            .Font.Size = 14
            .ParagraphFormat.LineSpacingRule = 5
            .ParagraphFormat.LineSpacing = wdApp.LinesToPoints(1.15)
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 6
        End With
        ntDoc.ShowSpellingErrors = False
        ntDoc.ShowGrammaticalErrors = False
        ntDoc.Save
        ntDoc.Close 0
        Set ntDoc = Nothing
    End If

    wdApp.NormalTemplate.Saved = True
    wdApp.Quit 0
    Set wdApp = Nothing
    ExApplyWordNormalDefaults = True
    Exit Function

ErrWd:
    On Error Resume Next
    If Not ntDoc Is Nothing Then
        ntDoc.Close 0
    End If
    If Not wdApp Is Nothing Then
        wdApp.Quit 0
    End If
    On Error GoTo 0
    ExApplyWordNormalDefaults = False
End Function

Public Sub ExcelSys_DeepCleanXlsmToXlsx()
    Dim fd As Object
    Dim rootPath As String
    Dim fso As Object
    Dim fileList As Collection
    Dim backupDir As String
    Dim stamp As String
    Dim prevSec As Long
    Dim prevAlerts As Boolean
    Dim prevEvents As Boolean
    Dim i As Long
    Dim srcPath As String
    Dim okCnt As Long
    Dim errCnt As Long

    On Error GoTo ErrInit
    Set fd = Application.FileDialog(4)
    fd.Title = "Chon thu muc chua cac tep Excel (.xlsm) can chuyen sach sang .xlsx"
    If fd.Show <> -1 Then
        Exit Sub
    End If
    rootPath = CStr(fd.SelectedItems(1))
    If Len(rootPath) = 0 Then
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fileList = New Collection
    ExCollectFilesRecursive fso, rootPath, ".xlsm", fileList

    If fileList.Count = 0 Then
        MsgBoxUni Unesc("Kh\u00F4ng t\u00ECm th\u1EA5y t\u1EC7p Excel (.xlsm) n\u00E0o trong th\u01B0 m\u1EE5c:") & vbCrLf & rootPath, 64, APP_NAME
        Exit Sub
    End If

    If MsgBoxUni( _
        Unesc("T\u00ECm th\u1EA5y ") & fileList.Count & Unesc(" t\u1EC7p .XLSM trong th\u01B0 m\u1EE5c \u0111\u00E3 ch\u1ECDn (\u0111\u00E3 lo\u1EA1i tr\u1EEB th\u01B0 m\u1EE5c BACKUP).") & vbCrLf & vbCrLf & _
        Unesc("\u2022 B\u1EA3n g\u1ED1c \u0111\u01B0\u1EE3c sao l\u01B0u an to\u00E0n v\u00E0o BACKUP\\*.xlsm.BAK (ch\u1ED1ng ghi \u0111\u00E8 t\u1EC7p \u0111\u00EDch).") & vbCrLf & _
        Unesc("\u2022 Kh\u00F3a Macro t\u1EF1 ch\u1EA1y, x\u00F3a s\u1EA1ch VBA & ActiveX Controls, l\u01B0u th\u00E0nh .XLSX s\u1EA1ch.") & vbCrLf & vbCrLf & _
        Unesc("B\u1EAFt \u0111\u1EA7u x\u1EED l\u00FD ngay b\u00E2y gi\u1EDD?"), _
        36, Unesc("RinExcel Fix - X\u1EED L\u00FD Excel (.XLSM -> .XLSX)")) <> 6 Then
        Exit Sub
    End If

    backupDir = fso.BuildPath(rootPath, "BACKUP")
    If Not fso.FolderExists(backupDir) Then
        fso.CreateFolder backupDir
    End If
    stamp = Format$(Now, "yyyymmdd_hhnnss")

    prevSec = Application.AutomationSecurity
    prevAlerts = Application.DisplayAlerts
    prevEvents = Application.EnableEvents
    On Error GoTo ErrRun
    Application.AutomationSecurity = 3
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    okCnt = 0
    errCnt = 0
    For i = 1 To fileList.Count
        srcPath = CStr(fileList(i))
        Application.StatusBar = "RinExcel Fix: Dang xu ly (" & i & "/" & fileList.Count & ") " & fso.GetFileName(srcPath)
        DoEvents
        If ExConvertSingleXlsmToXlsx(fso, srcPath, backupDir, stamp) Then
            okCnt = okCnt + 1
        Else
            errCnt = errCnt + 1
        End If
    Next i

    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.AutomationSecurity = prevSec

    MsgBoxUni _
        Unesc("HO\u00C0N T\u1EA4T X\u1EEC L\u00DD EXCEL (.XLSM -> .XLSX)!") & vbCrLf & vbCrLf & _
        Unesc("\u2022 Th\u00E0nh c\u00F4ng: ") & okCnt & Unesc(" t\u1EC7p .XLSX s\u1EA1ch (0 VBA / 0 ActiveX).") & vbCrLf & _
        Unesc("\u2022 L\u1ED7i / b\u1ECF qua: ") & errCnt & Unesc(" t\u1EC7p.") & vbCrLf & _
        Unesc("\u2022 B\u1EA3n sao g\u1ED1c \u0111\u01B0\u1EE3c gi\u1EEF an to\u00E0n t\u1EA1i: ") & backupDir, _
        64, Unesc("RinExcel Fix - Ho\u00E0n T\u1EA5t")
    Exit Sub

ErrRun:
    On Error Resume Next
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.AutomationSecurity = prevSec
    On Error GoTo 0
ErrInit:
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi x\u1EED l\u00FD chuy\u1EC3n \u0111\u1ED5i .XLSM -> .XLSX: ") & Err.Description, 48, APP_NAME
End Sub

Private Function ExConvertSingleXlsmToXlsx(ByVal fso As Object, ByVal srcPath As String, _
                                           ByVal backupDir As String, ByVal stamp As String) As Boolean
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim bakPath As String
    Dim outBase As String
    Dim outPath As String
    Dim idx As Long
    Dim i As Long

    On Error GoTo ErrOne
    bakPath = fso.BuildPath(backupDir, fso.GetFileName(srcPath) & "." & stamp & ".BAK")
    fso.CopyFile srcPath, bakPath, True

    outBase = fso.BuildPath(fso.GetParentFolderName(srcPath), fso.GetBaseName(srcPath))
    outPath = outBase & ".xlsx"
    idx = 1
    Do While fso.FileExists(outPath)
        outPath = outBase & "_clean" & CStr(idx) & ".xlsx"
        idx = idx + 1
    Loop

    Set wb = Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    If wb Is Nothing Then
        Exit Function
    End If

    On Error Resume Next
    For Each ws In wb.Worksheets
        For i = ws.OLEObjects.Count To 1 Step -1
            ws.OLEObjects(i).Delete
        Next i
    Next ws
    On Error GoTo ErrOne

    wb.SaveAs Filename:=outPath, FileFormat:=51
    wb.Close SaveChanges:=False
    Set wb = Nothing
    ExConvertSingleXlsmToXlsx = fso.FileExists(outPath)
    Exit Function

ErrOne:
    On Error Resume Next
    If Not wb Is Nothing Then
        wb.Close SaveChanges:=False
    End If
    On Error GoTo 0
    ExConvertSingleXlsmToXlsx = False
End Function

Private Sub ExCollectFilesRecursive(ByVal fso As Object, ByVal folderPath As String, _
                                    ByVal targetExt As String, ByRef outList As Collection)
    Dim fld As Object
    Dim f As Object
    Dim subFld As Object
    Dim extL As String

    On Error Resume Next
    Set fld = fso.GetFolder(folderPath)
    If fld Is Nothing Then
        Exit Sub
    End If

    For Each f In fld.Files
        If Left$(f.Name, 2) <> "~$" Then
            extL = "." & LCase$(fso.GetExtensionName(f.Name))
            If extL = LCase$(targetExt) Then
                outList.Add f.Path
            End If
        End If
    Next f

    For Each subFld In fld.SubFolders
        If UCase$(subFld.Name) <> "BACKUP" Then
            ExCollectFilesRecursive fso, subFld.Path, targetExt, outList
        End If
    Next subFld
    On Error GoTo 0
End Sub
