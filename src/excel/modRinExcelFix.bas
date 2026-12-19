Attribute VB_Name = "modRinExcelFix"
Option Explicit

' ==============================================================================
' RINEXCEL FIX v2.0.0 - ADD-IN EXCEL TU THEM DONG CAU HINH DAI, DAN DEU 1 TRANG,
'                       DONG BO FONT TNR, CHUAN HOA ANH, CHINH TA & SO TRANG
' [LOCKED & VERIFIED] - Tang 2: Excel Core Engine
' Ho tro: Excel 2010 - 2021 & Microsoft 365 (32-bit & 64-bit)
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Private Const SUB_APP_NAME As String = "RinExcel Fix"
Private Const ROW_PADDING_PT As Double = 5#
Private Const MIN_ROW_HEIGHT_PT As Double = 18#
Private Const SPLIT_ROW_THRESHOLD_PT As Double = 330#
Private Const MAX_ROW_HEIGHT_PT As Double = 409#
Private Const MSO_CONTROL_POPUP As Long = 10
Private Const MSO_CONTROL_BUTTON As Long = 1
Private Const MSO_TRUE As Long = -1
Private Const MENU_TAG As String = "RinExcelFix_MenuTag"
Private Const PAGENUM_SHAPE_TAG As String = "RinFix_PageNumTag"

Private mRibbon As Object
Private mExcelEvents As clsExcelAppEvents
Private mCheckedWbs As Object
Private mPrevCalc As XlCalculation
Private mPrevScreen As Boolean
Private mPrevEvents As Boolean
Private mPrevView As Long
Private mFastModeActive As Boolean

' ==============================================================================
' 1. KHOI TAO ADD-IN, PHIM TAT, MAC DINH FONT TNR & RIBBON CALLBACKS
' ==============================================================================

Public Sub Auto_Open()
    On Error Resume Next
    EnsureExcelEventsHooked
    Application.StandardFont = RINFIX_DEFAULT_FONT
    Application.OnKey "^+F", "'" & ThisWorkbook.Name & "'!Run_AllInOne"
    BuildLegacyMenu
    Rin_TriggerSilentStartupUpdateCheck
    On Error GoTo 0
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    Application.OnKey "^+F"
    RemoveLegacyMenu
    Set mExcelEvents = Nothing
    On Error GoTo 0
End Sub

Public Sub EnsureExcelEventsHooked()
    On Error Resume Next
    If mCheckedWbs Is Nothing Then Set mCheckedWbs = CreateObject("Scripting.Dictionary")
    If mExcelEvents Is Nothing Then
        Set mExcelEvents = New clsExcelAppEvents
        Set mExcelEvents.App = Excel.Application
    End If
    On Error GoTo 0
End Sub

Public Sub Ribbon_OnLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
    EnsureExcelEventsHooked
End Sub

Public Sub Ribbon_AllInOne(ByVal control As Object): Run_AllInOne: End Sub
Public Sub Ribbon_FitSinglePage(ByVal control As Object): Run_FitAndBalanceSinglePage: End Sub
Public Sub Ribbon_SyncFontTNR(ByVal control As Object): Run_SyncFontTimesNewRoman: End Sub
Public Sub Ribbon_ToggleAutoFont(ByVal control As Object): Rin_ToggleAutoFontPrompt SUB_APP_NAME: End Sub
Public Sub Ribbon_FitImages(ByVal control As Object): Run_FitImagesInCells: End Sub
Public Sub Ribbon_SpellCheckVN(ByVal control As Object): Excel_ShowSpellCheckerForm: End Sub
Public Sub Ribbon_PageNumbering(ByVal control As Object): Excel_ShowPageNumberForm: End Sub
Public Sub Ribbon_CenterCell(ByVal control As Object): Run_CenterCell: End Sub
Public Sub Ribbon_JustifyCell(ByVal control As Object): Run_JustifyCell: End Sub
Public Sub Ribbon_SmartAutoFit(ByVal control As Object): Run_SmartAutoFit: End Sub
Public Sub Ribbon_FitOnePageWide(ByVal control As Object): Run_FitOnePageWide: End Sub
Public Sub Ribbon_SplitOverflowRows(ByVal control As Object): Run_SplitOverflowRows: End Sub
Public Sub Ribbon_BalancePages(ByVal control As Object): Run_BalancePages: End Sub
Public Sub Ribbon_PrintPreview(ByVal control As Object): Run_PrintPreview: End Sub
Public Sub Ribbon_ResetLayout(ByVal control As Object): Run_ResetLayout: End Sub
Public Sub Ribbon_CheckUpdate(ByVal control As Object): Rin_CheckAndRunUpdateInteractive SUB_APP_NAME: End Sub
Public Sub Ribbon_ShowHelp(ByVal control As Object): Run_ShowHelp: End Sub

Private Sub BuildLegacyMenu()
    Dim cb As Object, pop As Object
    On Error Resume Next
    RemoveLegacyMenu
    Set cb = Application.CommandBars("Worksheet Menu Bar")
    If cb Is Nothing Then Exit Sub
    Set pop = cb.Controls.Add(Type:=MSO_CONTROL_POPUP, Temporary:=True)
    pop.Caption = "RinExcel Fix"
    pop.Tag = MENU_TAG
    AddLegacyBtn pop, "Fix Toan Bo & Tu Them Dong Dai (Ctrl+Shift+F)", "Run_AllInOne"
    AddLegacyBtn pop, "Dan Deu Trong 1 Trang", "Run_FitAndBalanceSinglePage"
    AddLegacyBtn pop, "Dong Bo Font Times New Roman", "Run_SyncFontTimesNewRoman"
    AddLegacyBtn pop, "Chuan Hoa Anh Trong O", "Run_FitImagesInCells"
    AddLegacyBtn pop, "Kiem Tra Chinh Ta Tieng Viet", "Excel_ShowSpellCheckerForm"
    AddLegacyBtn pop, "Danh Dau So Trang Tuy Chinh", "Excel_ShowPageNumberForm"
    AddLegacyBtn pop, "Cap Nhat Tu GitHub", "Run_CheckUpdateMenu"
    AddLegacyBtn pop, "Huong Dan & Ban Quyen", "Run_ShowHelp"
End Sub

Public Sub Run_CheckUpdateMenu()
    Rin_CheckAndRunUpdateInteractive SUB_APP_NAME
End Sub

Private Sub AddLegacyBtn(ByVal pop As Object, ByVal cap As String, ByVal procName As String)
    Dim btn As Object
    On Error Resume Next
    Set btn = pop.Controls.Add(Type:=MSO_CONTROL_BUTTON, Temporary:=True)
    btn.Caption = cap
    btn.OnAction = "'" & ThisWorkbook.Name & "'!" & procName
End Sub

Private Sub RemoveLegacyMenu()
    Dim cb As Object, ctrl As Object
    On Error Resume Next
    Set cb = Application.CommandBars("Worksheet Menu Bar")
    If cb Is Nothing Then Exit Sub
    For Each ctrl In cb.Controls
        If ctrl.Tag = MENU_TAG Then ctrl.Delete
    Next ctrl
End Sub

' ==============================================================================
' 2. DONG BO FONT TIMES NEW ROMAN KHI MO FILE (KE CA FILE TAI VE)
' ==============================================================================

Public Sub Excel_ApplyDefaultFontToNewWb(ByVal wb As Workbook)
    Dim ws As Object
    On Error Resume Next
    If wb Is Nothing Then Exit Sub
    If wb.IsAddin Then Exit Sub
    wb.Styles("Normal").Font.Name = RINFIX_DEFAULT_FONT
    For Each ws In wb.Worksheets
        If Not ws.ProtectContents Then
            ws.Cells.Font.Name = RINFIX_DEFAULT_FONT
        End If
    Next ws
    wb.Saved = True
    On Error GoTo 0
End Sub

Public Sub Excel_CheckAndPromptFontSync(ByVal wb As Workbook)
    Dim wbKey As String
    Dim msg As String
    Dim ans As Long

    On Error Resume Next
    EnsureExcelEventsHooked
    If Not Rin_GetAutoFontPromptEnabled() Then Exit Sub
    If wb Is Nothing Then Exit Sub
    If wb.IsAddin Then Exit Sub
    If Not Application.ActiveProtectedViewWindow Is Nothing Then Exit Sub

    wbKey = wb.FullName & "|" & wb.Name
    If mCheckedWbs.Exists(wbKey) Then Exit Sub
    mCheckedWbs(wbKey) = True

    If Not Excel_WbHasNonTnrFont(wb) Then Exit Sub

    msg = Replace(Uni("B\u1EA3ng t\u00EDnh [") & wb.Name & Uni("] c\u00F3 ph\u00F4ng ch\u1EEF ch\u01B0a \u0111\u1ED3ng b\u1ED9 chu\u1EA9n Times New Roman.\n\n") & _
          Uni("B\u1EA1n c\u00F3 ch\u1EA5p nh\u1EADn \u0111\u1ED3ng b\u1ED9 to\u00E0n b\u1ED9 sang font Times New Roman (gi\u1EEF nguy\u00EAn c\u1EE1 ch\u1EEF, in \u0111\u1EADm/nghi\u00EAng, m\u00E0u s\u1EAFc v\u00E0 c\u00F4ng th\u1EE9c) kh\u00F4ng?"), _
          "\n", vbCrLf)

    ans = Rin_MsgBox(msg, vbQuestion + vbYesNo, SUB_APP_NAME)
    If ans = vbYes Then
        ApplyTimesNewRomanToWorkbook wb, False
    End If
    On Error GoTo 0
End Sub

Private Function Excel_WbHasNonTnrFont(ByVal wb As Workbook) As Boolean
    Dim ws As Worksheet
    Dim dataRng As Range
    Dim fVal As Variant

    On Error Resume Next
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible And Not ws.ProtectContents Then
            Set dataRng = GetRealUsedRange(ws)
            If Not dataRng Is Nothing Then
                fVal = dataRng.Font.Name
                If IsNull(fVal) Then
                    Excel_WbHasNonTnrFont = True
                    Exit Function
                ElseIf StrComp(CStr(fVal), RINFIX_DEFAULT_FONT, vbTextCompare) <> 0 Then
                    Excel_WbHasNonTnrFont = True
                    Exit Function
                End If
            End If
        End If
    Next ws
    On Error GoTo 0
End Function

Public Sub Run_SyncFontTimesNewRoman()
    If ActiveWorkbook Is Nothing Then
        Rin_MsgBox Uni("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u1EC7p Excel tr\u01B0\u1EDBc!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If
    ApplyTimesNewRomanToWorkbook ActiveWorkbook, True
End Sub

Public Sub ApplyTimesNewRomanToWorkbook(ByVal wb As Workbook, ByVal showDoneMsg As Boolean)
    Dim ws As Worksheet
    Dim shp As Shape
    Dim syncedSheets As Long

    On Error GoTo ErrHandler
    BeginFastMode Nothing

    On Error Resume Next
    wb.Styles("Normal").Font.Name = RINFIX_DEFAULT_FONT
    For Each ws In wb.Worksheets
        If Not ws.ProtectContents Then
            ws.Cells.Font.Name = RINFIX_DEFAULT_FONT
            ws.UsedRange.Font.Name = RINFIX_DEFAULT_FONT
            For Each shp In ws.Shapes
                If shp.TextFrame2.HasText Then
                    shp.TextFrame2.TextRange.Font.Name = RINFIX_DEFAULT_FONT
                    shp.TextFrame2.TextRange.Font.NameComplexScript = RINFIX_DEFAULT_FONT
                End If
            Next shp
            syncedSheets = syncedSheets + 1
        End If
    Next ws
    On Error GoTo ErrHandler

    EndFastMode Nothing
    If showDoneMsg Then
        Rin_MsgBox Uni("\u0110\u00E3 \u0111\u1ED3ng b\u1ED9 ph\u00F4ng ch\u1EEF Times New Roman cho ") & syncedSheets & _
                   Uni(" trang t\u00EDnh (b\u1EA3o to\u00E0n 100% c\u00F4ng th\u1EE9c, c\u1EE1 ch\u1EEF & \u0111\u1ECBnh d\u1EA1ng)!"), _
                   vbInformation, SUB_APP_NAME
    End If
    Exit Sub
ErrHandler:
    EndFastMode Nothing
    Rin_MsgBox Uni("L\u1ED7i \u0111\u1ED3ng b\u1ED9 font Excel: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

' ==============================================================================
' 3. FIX TOAN BO: TU THEM DONG CAU HINH DAI + DAN DEU KIN TRANG + CHUAN HOA ANH
' ==============================================================================

Public Sub Run_AllInOne()
    Dim ws As Worksheet
    Dim ansCopy As Long
    Dim targetWs As Worksheet
    Dim longSplitCnt As Long, pageSplitCnt As Long, imgCnt As Long

    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then
        Rin_MsgBox Uni("Trang t\u00EDnh \u0111ang b\u1ECB kh\u00F3a (Protect Sheet). Vui l\u00F2ng m\u1EDF kh\u00F3a tr\u01B0\u1EDBc khi ch\u1EA1y!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    ansCopy = Rin_MsgBox(Replace(Uni("B\u1EA1n c\u00F3 mu\u1ED1n t\u1EA1o b\u1EA3n sao sheet '_InAn' \u0111\u1EC3 x\u1EED l\u00FD (gi\u1EEF nguy\u00EAn 100% b\u1EA3ng g\u1ED1c)?\n\n" & _
                         "- YES: T\u1EA1o sheet m\u1EDBi '_InAn' r\u1ED3i Fix to\u00E0n b\u1ED9.\n" & _
                         "- NO: Fix tr\u1EF1c ti\u1EBFp tr\u00EAn sheet hi\u1EC7n t\u1EA1i.\n" & _
                         "- CANCEL: H\u1EE7y b\u1ECF."), "\n", vbCrLf), vbQuestion + vbYesNoCancel, SUB_APP_NAME)
    If ansCopy = vbCancel Then Exit Sub

    If ansCopy = vbYes Then
        If ActiveWorkbook.ProtectStructure Then
            Rin_MsgBox Uni("Workbook \u0111ang b\u1ECB kh\u00F3a c\u1EA5u tr\u00FAc (Protect Structure), kh\u00F4ng th\u1EC3 t\u1EA1o sheet m\u1EDBi!"), vbExclamation, SUB_APP_NAME
            Exit Sub
        End If
        Set targetWs = DuplicateSheetForPrint(ws)
        If targetWs Is Nothing Then Exit Sub
    Else
        Set targetWs = ws
    End If

    On Error GoTo ErrHandler
    BeginFastMode targetWs

    Dim dataRng As Range
    Set dataRng = GetRealUsedRange(targetWs)
    If dataRng Is Nothing Then GoTo CleanExit

    ' Pha 1: Tu dong them dong noi tiep cho cac o cau hinh thiet bi qua dai (> 330pt / vuot tran 409pt)
    longSplitCnt = SplitSuperLongRowsInSheet(targetWs)

    ' Pha 2: Khop chieu cao toan bang (ke ca o gop) sieu toc tren RAM
    Set dataRng = GetRealUsedRange(targetWs)
    ApplySmartAutoFitRangeFast dataRng

    ' Pha 3: Gom gon toan bo cot vua khit 1 trang ngang & cap nhat PageSetup
    ApplyFitOnePageWide targetWs, dataRng

    ' Pha 4: Tach dong dai bi day qua ranh gioi ngat trang HPageBreak de lap kin khoang trong
    pageSplitCnt = ExecuteSplitOverflow(targetWs)

    ' Pha 5: Chuan hoa hinh anh nam gon chinh giua o khong mop meo
    Set dataRng = GetRealUsedRange(targetWs)
    imgCnt = FitImagesInWorksheet(targetWs, dataRng)

    ' Pha 6: Dan deu chieu cao dong lap kin trang in (khong du khoang trong)
    ApplyBalancePages targetWs, False

    EndFastMode targetWs
    targetWs.Activate
    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    On Error GoTo 0

    Dim doneMsg As String
    doneMsg = Replace(Uni("\u0110\u00E3 ho\u00E0n t\u1EA5t Fix To\u00E0n B\u1ED9 cho sheet [") & targetWs.Name & "]!\n" & _
              Uni("- S\u1ED1 d\u00F2ng ph\u1EE5 t\u1EF1 th\u00EAm cho c\u1EA5u h\u00ECnh/n\u1ED9i dung d\u00E0i: ") & (longSplitCnt + pageSplitCnt) & "\n" & _
              Uni("- S\u1ED1 h\u00ECnh \u1EA3nh \u0111\u00E3 c\u0103n g\u1ECDn trong \u00F4: ") & imgCnt & "\n" & _
              Uni("- \u0110\u00E3 d\u00E0n \u0111\u1EC1u n\u1ED9i dung k\u00EDn trang, kh\u00F4ng d\u01B0 kho\u1EA3ng tr\u1ED1ng."), "\n", vbCrLf)
    Rin_MsgBox doneMsg, vbInformation, SUB_APP_NAME
    Exit Sub

CleanExit:
    EndFastMode targetWs
    Exit Sub
ErrHandler:
    EndFastMode targetWs
    Rin_MsgBox Uni("C\u00F3 l\u1ED7i khi ch\u1EA1y Fix To\u00E0n B\u1ED9: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_FitAndBalanceSinglePage()
    ' Dan deu tron ven toan bo noi dung gon trong DUNG 1 TRANG IN duy nhat (va tu them dong neu o qua dai > 330pt)
    Dim ws As Worksheet
    Dim dataRng As Range
    Dim addedRows As Long

    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then
        Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a (Protect Sheet)!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If

    On Error GoTo ErrHandler
    BeginFastMode ws
    Set dataRng = GetRealUsedRange(ws)
    If dataRng Is Nothing Then
        EndFastMode ws
        Exit Sub
    End If

    addedRows = SplitSuperLongRowsInSheet(ws)
    Set dataRng = GetRealUsedRange(ws)
    ApplySmartAutoFitRangeFast dataRng
    FitImagesInWorksheet ws, dataRng

    On Error Resume Next
    Application.PrintCommunication = False
    ws.ResetAllPageBreaks
    With ws.PageSetup
        .PrintArea = dataRng.Address
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
    End With
    Application.PrintCommunication = True
    On Error GoTo ErrHandler

    ' Neu bang ngan hon 1 trang -> phan bo deu khoang trong con du de lap day 1 trang
    ApplyBalancePages ws, True

    EndFastMode ws
    On Error Resume Next
    ActiveWindow.View = xlPageBreakPreview
    On Error GoTo 0

    Rin_MsgBox Replace(Uni("\u0110\u00E3 gom g\u1ECDn v\u00E0 d\u00E0n \u0111\u1EC1u to\u00E0n b\u1ED9 n\u1ED9i dung v\u1EEBa kh\u00EDt 1 trang in!\n" & _
               "- D\u00F2ng ph\u1EE5 t\u1EF1 th\u00EAm cho n\u1ED9i dung qu\u00E1 d\u00E0i: ") & addedRows, "\n", vbCrLf), _
               vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i D\u00E0n \u0110\u1EC1u 1 Trang: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

' ==============================================================================
' 4. THUAT TOAN TU DONG THEM DONG KHI CAU HINH THIET BI QUA DAI (MULTI-COLUMN)
' ==============================================================================

Private Function SplitSuperLongRowsInSheet(ByVal ws As Worksheet) As Long
    Dim dataRng As Range
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    Dim r As Long, c As Long
    Dim cell As Range, ma As Range
    Dim neededH As Double
    Dim rowNeedsSplit As Boolean
    Dim part1Arr() As String, part2Arr() As String
    Dim colSplitFlag() As Boolean
    Dim anySplitInRow As Boolean
    Dim p1 As String, p2 As String
    Dim totalInserted As Long
    Dim guard As Long

    Set dataRng = GetRealUsedRange(ws)
    If dataRng Is Nothing Then Exit Function

    fRow = dataRng.Row
    lRow = dataRng.Row + dataRng.Rows.Count - 1
    fCol = dataRng.Column
    lCol = dataRng.Column + dataRng.Columns.Count - 1

    r = fRow
    guard = 0
    Do While r <= lRow And guard < 500
        If Not ws.Rows(r).Hidden And Not RowHasVerticalMerge(ws, r, fCol, lCol) Then
            rowNeedsSplit = False
            For c = fCol To lCol
                If Not ws.Columns(c).Hidden Then
                    Set cell = ws.Cells(r, c)
                    If cell.MergeCells Then
                        Set ma = cell.MergeArea
                        If ma.Rows.Count = 1 And cell.Column = ma.Column Then
                            neededH = MeasureCellHeight(ws, ma)
                            If neededH > SPLIT_ROW_THRESHOLD_PT Then rowNeedsSplit = True: Exit For
                        End If
                    ElseIf Len(GetCellTextSafe(cell)) > 60 Then
                        neededH = MeasureCellHeight(ws, cell)
                        If neededH > SPLIT_ROW_THRESHOLD_PT Then rowNeedsSplit = True: Exit For
                    End If
                End If
            Next c

            If rowNeedsSplit Then
                ReDim part1Arr(fCol To lCol)
                ReDim part2Arr(fCol To lCol)
                ReDim colSplitFlag(fCol To lCol)
                anySplitInRow = False

                For c = fCol To lCol
                    If Not ws.Columns(c).Hidden Then
                        Set cell = ws.Cells(r, c)
                        If Not cell.HasFormula Then
                            If Not cell.MergeCells Or cell.Column = cell.MergeArea.Column Then
                                Set ma = IIf(cell.MergeCells, cell.MergeArea, cell)
                                If MeasureCellHeight(ws, ma) > SPLIT_ROW_THRESHOLD_PT Then
                                    If SplitTextToFitHeight(ws, cell, GetCellTextSafe(cell), SPLIT_ROW_THRESHOLD_PT, p1, p2) Then
                                        part1Arr(c) = p1
                                        part2Arr(c) = p2
                                        colSplitFlag(c) = True
                                        anySplitInRow = True
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next c

                If anySplitInRow Then
                    guard = guard + 1
                    ws.Rows(r + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
                    lRow = lRow + 1
                    CopyHorizontalMerges ws, r, r + 1, fCol, lCol

                    ' Xoa trang du lieu dong phu o cac cot so/cong thuc, chi dien phan van ban tiep theo
                    For c = fCol To lCol
                        If colSplitFlag(c) Then
                            ws.Cells(r, c).WrapText = True
                            ws.Cells(r + 1, c).WrapText = True
                            SafeSetCellText ws.Cells(r, c), part1Arr(c)
                            SafeSetCellText ws.Cells(r + 1, c), part2Arr(c)
                        ElseIf Not ws.Cells(r + 1, c).MergeCells Or ws.Cells(r + 1, c).Column = ws.Cells(r + 1, c).MergeArea.Column Then
                            ws.Cells(r + 1, c).ClearContents
                        End If
                    Next c

                    ' Xoa duong ke ngang ngan cach giua 2 manh tach trong cung trang de nhin nhu 1 o lien mach
                    On Error Resume Next
                    ws.Range(ws.Cells(r, fCol), ws.Cells(r, lCol)).Borders(xlEdgeBottom).LineStyle = xlNone
                    ws.Range(ws.Cells(r + 1, fCol), ws.Cells(r + 1, lCol)).Borders(xlEdgeTop).LineStyle = xlNone
                    On Error GoTo 0

                    ApplySmartAutoFitRangeFast ws.Range(ws.Cells(r, fCol), ws.Cells(r + 1, lCol))
                    totalInserted = totalInserted + 1
                    ' Tiep tuc kiem tra r + 1 o vong lap tiep theo neu phan con lai van > 330pt!
                End If
            End If
        End If
        r = r + 1
    Loop

    SplitSuperLongRowsInSheet = totalInserted
End Function

' ==============================================================================
' 5. THUAT TOAN DO CHIEU CAO SIEU TOC TREN RAM, TACH TRAN TRANG & DAN DEU TRANG
' ==============================================================================

Private Sub ApplySmartAutoFitRangeFast(ByVal rng As Range)
    Dim ws As Worksheet
    Dim r As Long, c As Long
    Dim rStart As Long, rEnd As Long, cStart As Long, cEnd As Long
    Dim nRows As Long, nCols As Long
    Dim vals As Variant
    Dim hasAnyMerge As Boolean
    Dim cell As Range, ma As Range
    Dim neededH As Double, maxRowH As Double
    Dim cellStr As String

    If rng Is Nothing Then Exit Sub
    Set ws = rng.Worksheet
    rStart = rng.Row
    nRows = rng.Rows.Count
    rEnd = rStart + nRows - 1
    cStart = rng.Column
    nCols = rng.Columns.Count
    cEnd = cStart + nCols - 1

    ' Nap toan bo gia tri vao mang RAM 1 lan duy nhat (giam 90% giao tiep COM)
    vals = rng.Value2
    hasAnyMerge = (IsNull(rng.MergeCells) Or rng.MergeCells = True)

    For r = rStart To rEnd
        If Not ws.Rows(r).Hidden Then
            maxRowH = MIN_ROW_HEIGHT_PT
            For c = cStart To cEnd
                If Not ws.Columns(c).Hidden Then
                    If hasAnyMerge Then
                        Set cell = ws.Cells(r, c)
                        If cell.MergeCells Then
                            Set ma = cell.MergeArea
                            If ma.Rows.Count = 1 And cell.Column = ma.Column Then
                                neededH = MeasureCellHeight(ws, ma)
                                If neededH > maxRowH Then maxRowH = neededH
                            End If
                        Else
                            cellStr = FastArrayText(vals, r - rStart + 1, c - cStart + 1, nRows, nCols)
                            If Len(cellStr) > 0 Then
                                cell.WrapText = True
                                neededH = MeasureCellHeightWithText(cell, cellStr)
                                If neededH > maxRowH Then maxRowH = neededH
                            End If
                        End If
                    Else
                        cellStr = FastArrayText(vals, r - rStart + 1, c - cStart + 1, nRows, nCols)
                        If Len(cellStr) > 0 Then
                            Set cell = ws.Cells(r, c)
                            cell.WrapText = True
                            neededH = MeasureCellHeightWithText(cell, cellStr)
                            If neededH > maxRowH Then maxRowH = neededH
                        End If
                    End If
                End If
            Next c
            If maxRowH > MAX_ROW_HEIGHT_PT Then maxRowH = MAX_ROW_HEIGHT_PT
            If Abs(ws.Rows(r).RowHeight - maxRowH) > 0.5 Then
                ws.Rows(r).RowHeight = maxRowH
            End If
        End If
    Next r
End Sub

Private Function FastArrayText(ByRef vals As Variant, ByVal lr As Long, ByVal lc As Long, _
                               ByVal nRows As Long, ByVal nCols As Long) As String
    Dim v As Variant
    On Error Resume Next
    If nRows = 1 And nCols = 1 Then
        v = vals
    Else
        v = vals(lr, lc)
    End If
    If IsEmpty(v) Or IsError(v) Then
        FastArrayText = ""
    Else
        FastArrayText = CStr(v)
    End If
    On Error GoTo 0
End Function

Private Function MeasureCellHeight(ByVal ws As Worksheet, ByVal targetArea As Range) As Double
    Dim txt As String
    txt = GetCellTextSafe(targetArea.Cells(1, 1))
    MeasureCellHeight = MeasureCellHeightWithText(targetArea, txt)
End Function

Private Function MeasureCellHeightWithText(ByVal targetArea As Range, ByVal txt As String) As Double
    Dim totalWidthPt As Double
    Dim fSize As Double
    Dim fBold As Boolean
    Dim linesCount As Long
    Dim lineHeightPt As Double

    If Len(txt) = 0 Then
        MeasureCellHeightWithText = MIN_ROW_HEIGHT_PT
        Exit Function
    End If

    totalWidthPt = targetArea.Width
    If totalWidthPt < 12# Then totalWidthPt = 12#

    On Error Resume Next
    If IsNull(targetArea.Cells(1, 1).Font.Size) Then
        fSize = Application.StandardFontSize
    Else
        fSize = CDbl(targetArea.Cells(1, 1).Font.Size)
    End If
    If fSize <= 0# Then fSize = 11#

    If IsNull(targetArea.Cells(1, 1).Font.Bold) Then
        fBold = True
    Else
        fBold = CBool(targetArea.Cells(1, 1).Font.Bold)
    End If
    On Error GoTo 0

    linesCount = EstimateWrappedLines(txt, totalWidthPt, fSize, fBold)
    lineHeightPt = fSize * 1.36
    MeasureCellHeightWithText = (linesCount * lineHeightPt) + ROW_PADDING_PT
    If MeasureCellHeightWithText < MIN_ROW_HEIGHT_PT Then MeasureCellHeightWithText = MIN_ROW_HEIGHT_PT
End Function

Private Function EstimateWrappedLines(ByVal txt As String, ByVal widthPt As Double, _
                                      ByVal fSize As Double, ByVal fBold As Boolean) As Long
    Dim paras() As String
    Dim i As Long
    Dim avgCharPt As Double
    Dim charsPerLine As Long
    Dim totalLines As Long
    Dim pLen As Long

    avgCharPt = fSize * IIf(fBold, 0.55, 0.51)
    charsPerLine = Int((widthPt - 6#) / avgCharPt)
    If charsPerLine < 4 Then charsPerLine = 4

    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    paras = Split(txt, vbLf)

    totalLines = 0
    For i = LBound(paras) To UBound(paras)
        pLen = Len(paras(i))
        If pLen = 0 Then
            totalLines = totalLines + 1
        Else
            totalLines = totalLines + Int((pLen - 1) / charsPerLine) + 1
        End If
    Next i
    If totalLines < 1 Then totalLines = 1
    EstimateWrappedLines = totalLines
End Function

Private Sub ApplyFitOnePageWide(ByVal ws As Worksheet, ByVal dataRng As Range)
    On Error Resume Next
    Application.PrintCommunication = False
    ws.ResetAllPageBreaks
    With ws.PageSetup
        .PrintArea = dataRng.Address
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
    End With
    Application.PrintCommunication = True
    On Error GoTo 0
End Sub

Private Function ExecuteSplitOverflow(ByVal ws As Worksheet) As Long
    Dim dataRng As Range
    Dim fRow As Long, lRow As Long, fCol As Long, lCol As Long
    Dim pbIdx As Long, pbCount As Long
    Dim breakRow As Long, pageStartRow As Long
    Dim pageUsablePt As Double, usedPt As Double, availPt As Double
    Dim r As Long, c As Long
    Dim part1Arr() As String, part2Arr() As String
    Dim colSplitFlag() As Boolean
    Dim anySplit As Boolean
    Dim cell As Range, p1 As String, p2 As String
    Dim splitDone As Long, guard As Long

    Set dataRng = GetRealUsedRange(ws)
    If dataRng Is Nothing Then Exit Function

    fRow = dataRng.Row
    lRow = dataRng.Row + dataRng.Rows.Count - 1
    fCol = dataRng.Column
    lCol = dataRng.Column + dataRng.Columns.Count - 1

    splitDone = 0
    pbIdx = 1
    guard = 0

    Do
        guard = guard + 1
        If guard > 300 Then Exit Do

        pbCount = GetHPageBreakCountSafe(ws)
        If pbIdx > pbCount Then Exit Do

        breakRow = GetHPageBreakRowSafe(ws, pbIdx)
        If breakRow <= fRow Or breakRow > lRow Then Exit Do

        If pbIdx = 1 Then
            pageStartRow = fRow
        Else
            pageStartRow = GetHPageBreakRowSafe(ws, pbIdx - 1)
        End If

        pageUsablePt = GetEffectiveSheetPageHeightPt(ws, dataRng, (pbIdx > 1))
        If pageUsablePt < 100# Then pageUsablePt = 680#

        usedPt = 0#
        For r = pageStartRow To breakRow - 1
            If Not ws.Rows(r).Hidden Then usedPt = usedPt + ws.Rows(r).RowHeight
        Next r

        availPt = pageUsablePt - usedPt
        If availPt >= 40# And Not RowHasVerticalMerge(ws, breakRow, fCol, lCol) Then
            ReDim part1Arr(fCol To lCol)
            ReDim part2Arr(fCol To lCol)
            ReDim colSplitFlag(fCol To lCol)
            anySplit = False

            For c = fCol To lCol
                If Not ws.Columns(c).Hidden Then
                    Set cell = ws.Cells(breakRow, c)
                    If Not cell.HasFormula Then
                        If Not cell.MergeCells Or cell.Column = cell.MergeArea.Column Then
                            If Len(GetCellTextSafe(cell)) > 28 Then
                                If SplitTextToFitHeight(ws, cell, GetCellTextSafe(cell), availPt, p1, p2) Then
                                    part1Arr(c) = p1
                                    part2Arr(c) = p2
                                    colSplitFlag(c) = True
                                    anySplit = True
                                End If
                            End If
                        End If
                    End If
                End If
            Next c

            If anySplit Then
                ws.Rows(breakRow + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
                lRow = lRow + 1
                Set dataRng = ws.Range(ws.Cells(fRow, fCol), ws.Cells(lRow, lCol))
                ws.PageSetup.PrintArea = dataRng.Address

                CopyHorizontalMerges ws, breakRow, breakRow + 1, fCol, lCol
                For c = fCol To lCol
                    If colSplitFlag(c) Then
                        SafeSetCellText ws.Cells(breakRow, c), part1Arr(c)
                        SafeSetCellText ws.Cells(breakRow + 1, c), part2Arr(c)
                    ElseIf Not ws.Cells(breakRow + 1, c).MergeCells Or ws.Cells(breakRow + 1, c).Column = ws.Cells(breakRow + 1, c).MergeArea.Column Then
                        ws.Cells(breakRow + 1, c).ClearContents
                    End If
                Next c

                ApplySmartAutoFitRangeFast ws.Range(ws.Cells(breakRow, fCol), ws.Cells(breakRow + 1, lCol))
                splitDone = splitDone + 1
            End If
        End If

        pbIdx = pbIdx + 1
    Loop

    ExecuteSplitOverflow = splitDone
End Function

Private Function SplitTextToFitHeight(ByVal ws As Worksheet, ByVal cell As Range, _
                                      ByVal fullTxt As String, ByVal availPt As Double, _
                                      ByRef outPart1 As String, ByRef outPart2 As String) As Boolean
    Dim targetArea As Range
    Dim totalW As Double
    Dim fSize As Double, fBold As Boolean
    Dim lineH As Double, maxLines As Long
    Dim avgCharPt As Double, charsPerLine As Long
    Dim normTxt As String
    Dim lines() As String
    Dim idx As Long, usedLines As Long, lineNeed As Long
    Dim builtP1 As String
    Dim approxChars As Long, cutPos As Long

    Set targetArea = IIf(cell.MergeCells, cell.MergeArea, cell)
    totalW = targetArea.Width
    If totalW < 20# Then Exit Function

    On Error Resume Next
    fSize = IIf(IsNull(cell.Font.Size), Application.StandardFontSize, CDbl(cell.Font.Size))
    If fSize <= 0# Then fSize = 11#
    fBold = IIf(IsNull(cell.Font.Bold), True, CBool(cell.Font.Bold))
    On Error GoTo 0

    lineH = fSize * 1.36
    maxLines = Int((availPt - ROW_PADDING_PT - 3#) / lineH)
    If maxLines < 1 Then Exit Function

    avgCharPt = fSize * IIf(fBold, 0.55, 0.51)
    charsPerLine = Int((totalW - 6#) / avgCharPt)
    If charsPerLine < 6 Then charsPerLine = 6

    normTxt = Replace(Replace(fullTxt, vbCrLf, vbLf), vbCr, vbLf)

    ' Uu tien 1: Tach theo tung dong thong so ky thuat (vbLf) de khong cat ngang y cau hinh thiet bi
    If InStr(1, normTxt, vbLf) > 0 Then
        lines = Split(normTxt, vbLf)
        usedLines = 0
        builtP1 = ""
        For idx = LBound(lines) To UBound(lines)
            If Len(lines(idx)) = 0 Then
                lineNeed = 1
            Else
                lineNeed = Int((Len(lines(idx)) - 1) / charsPerLine) + 1
            End If
            If usedLines + lineNeed <= maxLines Then
                If Len(builtP1) > 0 Then builtP1 = builtP1 & vbLf
                builtP1 = builtP1 & lines(idx)
                usedLines = usedLines + lineNeed
            Else
                Exit For
            End If
        Next idx

        If Len(Trim$(builtP1)) > 0 And idx <= UBound(lines) Then
            Dim remBuilder As String
            Dim k As Long
            remBuilder = ""
            For k = idx To UBound(lines)
                If Len(remBuilder) > 0 Then remBuilder = remBuilder & vbLf
                remBuilder = remBuilder & lines(k)
            Next k
            If Len(Trim$(remBuilder)) > 0 Then
                outPart1 = builtP1
                outPart2 = remBuilder
                SplitTextToFitHeight = True
                Exit Function
            End If
        End If
    End If

    ' Uu tien 2: Doan van dai lien mach khong co vbLf -> Tach theo ranh gioi tu (" ")
    approxChars = maxLines * charsPerLine
    If approxChars >= Len(normTxt) Or approxChars < 10 Then Exit Function

    cutPos = approxChars
    Do While cutPos > 10
        If Mid$(normTxt, cutPos, 1) = " " Or Mid$(normTxt, cutPos, 1) = vbLf Then Exit Do
        cutPos = cutPos - 1
    Loop
    If cutPos <= 10 Then cutPos = approxChars

    outPart1 = Trim$(Left$(normTxt, cutPos))
    outPart2 = Trim$(Mid$(normTxt, cutPos + 1))

    If Len(outPart1) = 0 Or Len(outPart2) = 0 Then Exit Function
    SplitTextToFitHeight = True
End Function

Private Sub ApplyBalancePages(ByVal ws As Worksheet, ByVal forceSinglePageFill As Boolean)
    Dim dataRng As Range
    Dim fRow As Long, lRow As Long
    Dim pbCount As Long, i As Long
    Dim pStart As Long, pEnd As Long
    Dim pageUsablePt As Double, usedPt As Double, remPt As Double
    Dim visRows As Long, addPerRow As Double, r As Long

    Set dataRng = GetRealUsedRange(ws)
    If dataRng Is Nothing Then Exit Sub
    fRow = dataRng.Row
    lRow = dataRng.Row + dataRng.Rows.Count - 1

    pbCount = GetHPageBreakCountSafe(ws)

    ' Truong hop toan bo bang nam trong 1 trang duy nhat (pbCount = 0)
    If pbCount <= 0 Then
        pageUsablePt = GetEffectiveSheetPageHeightPt(ws, dataRng, False)
        If pageUsablePt < 100# Then Exit Sub
        usedPt = 0#: visRows = 0
        For r = fRow To lRow
            If Not ws.Rows(r).Hidden Then
                usedPt = usedPt + ws.Rows(r).RowHeight
                visRows = visRows + 1
            End If
        Next r
        remPt = pageUsablePt - usedPt
        If visRows > 0 And remPt >= 10# Then
            ' Chi dan deu khi bang da chiem >= 35% trang (hoac forceSinglePageFill) de tranh keo gian 2 dong qua lo
            If forceSinglePageFill Or (usedPt >= pageUsablePt * 0.35) Then
                addPerRow = (remPt * 0.85) / visRows
                If addPerRow > 28# Then addPerRow = 28#
                For r = fRow To lRow
                    If Not ws.Rows(r).Hidden Then
                        If ws.Rows(r).RowHeight + addPerRow <= MAX_ROW_HEIGHT_PT Then
                            ws.Rows(r).RowHeight = ws.Rows(r).RowHeight + addPerRow
                        End If
                    End If
                Next r
            End If
        End If
        Exit Sub
    End If

    ' Truong hop bang nhieu trang: Dan deu trang 1..pbCount va trang cuoi (pbCount + 1)
    For i = 1 To pbCount + 1
        If i = 1 Then
            pStart = fRow
        Else
            pStart = GetHPageBreakRowSafe(ws, i - 1)
        End If
        If i <= pbCount Then
            pEnd = GetHPageBreakRowSafe(ws, i) - 1
        Else
            pEnd = lRow
        End If

        If pStart > 0 And pEnd >= pStart And pEnd <= lRow Then
            pageUsablePt = GetEffectiveSheetPageHeightPt(ws, dataRng, (i > 1))
            usedPt = 0#: visRows = 0
            For r = pStart To pEnd
                If Not ws.Rows(r).Hidden Then
                    usedPt = usedPt + ws.Rows(r).RowHeight
                    visRows = visRows + 1
                End If
            Next r
            remPt = pageUsablePt - usedPt
            If visRows > 0 And remPt >= 8# Then
                ' Voi trang giua: luon lap kin; voi trang cuoi: lap kin neu chiem >= 45% trang
                If (i <= pbCount) Or (usedPt >= pageUsablePt * 0.45) Then
                    addPerRow = (remPt * 0.82) / visRows
                    If addPerRow > 24# Then addPerRow = 24#
                    For r = pStart To pEnd
                        If Not ws.Rows(r).Hidden Then
                            If ws.Rows(r).RowHeight + addPerRow <= MAX_ROW_HEIGHT_PT Then
                                ws.Rows(r).RowHeight = ws.Rows(r).RowHeight + addPerRow
                            End If
                        End If
                    Next r
                End If
            End If
        End If
    Next i
End Sub

Private Function GetEffectiveSheetPageHeightPt(ByVal ws As Worksheet, ByVal dataRng As Range, _
                                               ByVal isSubsequentPage As Boolean) As Double
    Dim paperW As Double, paperH As Double, tmp As Double
    Dim usablePaperW As Double, usablePaperH As Double
    Dim sheetDataW As Double, effScale As Double
    Dim sheetPageH As Double, titleH As Double

    On Error Resume Next
    ' Xac dinh kich thuoc giay goc (Points: 1 inch = 72pt)
    Select Case ws.PageSetup.PaperSize
        Case xlPaperA3:     paperW = 841.89: paperH = 1190.55
        Case xlPaperLetter: paperW = 612#:   paperH = 792#
        Case xlPaperLegal:  paperW = 612#:   paperH = 1008#
        Case Else:          paperW = 595.28: paperH = 841.89 ' Mac dinh A4
    End Select

    If ws.PageSetup.Orientation = xlLandscape Then
        tmp = paperW: paperW = paperH: paperH = tmp
    End If

    usablePaperW = paperW - ws.PageSetup.LeftMargin - ws.PageSetup.RightMargin
    usablePaperH = paperH - ws.PageSetup.TopMargin - ws.PageSetup.BottomMargin
    If usablePaperW < 100# Then usablePaperW = 480#
    If usablePaperH < 100# Then usablePaperH = 720#

    effScale = 1#
    If IsNumeric(ws.PageSetup.Zoom) And ws.PageSetup.Zoom <> False Then
        If CDbl(ws.PageSetup.Zoom) >= 10# Then effScale = CDbl(ws.PageSetup.Zoom) / 100#
    ElseIf ws.PageSetup.FitToPagesWide = 1 Then
        sheetDataW = dataRng.Width
        If sheetDataW > usablePaperW And sheetDataW > 10# Then
            effScale = usablePaperW / sheetDataW
        End If
    End If
    If effScale < 0.1 Then effScale = 0.1

    sheetPageH = usablePaperH / effScale

    ' Tru chieu cao dong tieu de lap lai (PrintTitleRows) tren cac trang >= 2
    If isSubsequentPage Then
        If Len(ws.PageSetup.PrintTitleRows) > 0 Then
            titleH = ws.Range(ws.PageSetup.PrintTitleRows).Height
            If titleH > 0# And titleH < sheetPageH * 0.4 Then
                sheetPageH = sheetPageH - titleH
            End If
        End If
    End If
    On Error GoTo 0
    GetEffectiveSheetPageHeightPt = sheetPageH
End Function

' ==============================================================================
' 6. QUET & CHUAN HOA HINH ANH TRONG O / O GOP EXCEL (KHONG MOP MEO)
' ==============================================================================

Public Sub Run_FitImagesInCells()
    Dim ws As Worksheet
    Dim rng As Range
    Dim cnt As Long

    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then
        Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a (Protect Sheet)!"), vbExclamation, SUB_APP_NAME
        Exit Sub
    End If
    Set rng = GetTargetRange(ws)

    On Error GoTo ErrHandler
    BeginFastMode ws
    cnt = FitImagesInWorksheet(ws, rng)
    EndFastMode ws

    Rin_MsgBox Uni("\u0110\u00E3 qu\u00E9t v\u00E0 c\u0103n g\u1ECDn \u0111\u1EB9p ") & cnt & _
               Uni(" h\u00ECnh \u1EA3nh v\u1EEBa kh\u00EDt khung \u00F4/c\u1ED9t (gi\u1EEF nguy\u00EAn t\u1EF7 l\u1EC7, kh\u00F4ng m\u00F3p m\u00E9o)!"), _
               vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i chu\u1EA9n h\u00F3a \u1EA3nh Excel: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Function FitImagesInWorksheet(ByVal ws As Worksheet, ByVal filterRng As Range) As Long
    Dim shp As Shape
    Dim anchorCell As Range, area As Range
    Dim padPt As Double
    Dim boxW As Double, boxH As Double
    Dim origRatio As Double, targetH As Double
    Dim fixedCnt As Long

    padPt = 3#
    On Error Resume Next
    For Each shp In ws.Shapes
        If shp.AlternativeText <> PAGENUM_SHAPE_TAG Then
            ' Chi xu ly Picture (13), LinkedPicture (11), Graphic (28)
            If shp.Type = 13 Or shp.Type = 11 Or shp.Type = 28 Then
                Set anchorCell = shp.TopLeftCell
                If Not anchorCell Is Nothing Then
                    If filterRng Is Nothing Or Not Application.Intersect(anchorCell, filterRng) Is Nothing Then
                        Set area = IIf(anchorCell.MergeCells, anchorCell.MergeArea, anchorCell)
                        shp.LockAspectRatio = MSO_TRUE

                        ' Khoi phuc ty le goc neu anh da bi keo mop meo truoc do
                        If shp.Width > 1 And shp.Height > 1 Then
                            shp.ScaleHeight 1!, MSO_TRUE
                            shp.ScaleWidth 1!, MSO_TRUE
                        End If

                        If shp.Width > 1 And shp.Height > 1 Then
                            origRatio = shp.Height / shp.Width
                            boxW = area.Width - (padPt * 2#)
                            If boxW < 12# Then boxW = 12#

                            ' Neu o don (1 dong) dang o chieu cao mac dinh qua hep (< 32pt), mo rong dong vua anh (toi da 160pt)
                            If area.Rows.Count = 1 And area.Height < 32# Then
                                targetH = (boxW * origRatio) + (padPt * 2#)
                                If targetH > 160# Then targetH = 160#
                                If targetH > area.RowHeight Then area.RowHeight = targetH
                            End If

                            boxH = area.Height - (padPt * 2#)
                            If boxH < 12# Then boxH = 12#

                            shp.LockAspectRatio = MSO_TRUE
                            shp.Width = boxW
                            If shp.Height > boxH Then
                                shp.Height = boxH
                            End If

                            shp.Left = area.Left + (area.Width - shp.Width) / 2#
                            shp.Top = area.Top + (area.Height - shp.Height) / 2#
                            shp.Placement = xlMoveAndSize
                            fixedCnt = fixedCnt + 1
                        End If
                    End If
                End If
            End If
        End If
    Next shp
    On Error GoTo 0
    FitImagesInWorksheet = fixedCnt
End Function

' ==============================================================================
' 7. DANH DAU TRANG TUY CHINH CHUYEN SAU TRONG EXCEL (NATIVE + PAGE MARGIN TAGS)
' ==============================================================================

Public Sub Excel_ApplyCustomPageNumbers(ByVal vPos As Long, _
                                        ByVal hPos As Long, _
                                        ByVal fmtStyle As Long, _
                                        ByVal startPhysPage As Long, _
                                        ByVal startDisplayNum As Long, _
                                        ByVal filterMode As Long, _
                                        ByVal pageListExpr As String, _
                                        ByVal clearOld As Boolean)
    Dim ws As Worksheet
    Dim dataRng As Range
    Dim pageDict As Object
    Dim hfCode As String
    Dim offsetVal As Long

    If Not ValidateActiveSheet(ws) Then Exit Sub
    If startPhysPage < 1 Then startPhysPage = 1
    If startDisplayNum >= 1 Then
        offsetVal = startDisplayNum - startPhysPage
    Else
        offsetVal = 0
    End If

    On Error GoTo ErrHandler
    BeginFastMode ws

    If clearOld Then
        ClearAllExcelPageNumbers ws
    End If

    Set dataRng = GetRealUsedRange(ws)
    Set pageDict = Rin_ParsePageSet(pageListExpr, 2000)

    ' Truong hop 1: Native Header/Footer cua Excel dap ung chinh xac 100%
    ' (Danh tat ca trang tu trang 1, HOAC bat dau tu trang 2 va an trang 1)
    Dim canUseNative As Boolean
    canUseNative = False
    If filterMode = 0 And startPhysPage = 1 Then
        canUseNative = True
    ElseIf filterMode = 0 And startPhysPage = 2 Then
        canUseNative = True
    ElseIf filterMode = 1 And startPhysPage <= 2 And pageDict.Count = 1 And pageDict.Exists("1") Then
        canUseNative = True
    End If

    If canUseNative Then
        hfCode = BuildExcelNativeHfString(fmtStyle)
        On Error Resume Next
        Application.PrintCommunication = False
        With ws.PageSetup
            If startPhysPage = 2 Or (filterMode = 1 And pageDict.Exists("1")) Then
                .DifferentFirstPageHeaderFooter = True
            Else
                .DifferentFirstPageHeaderFooter = False
            End If
            If offsetVal = 0 Then
                .FirstPageNumber = xlAutomatic
            Else
                .FirstPageNumber = 1 + offsetVal
            End If
            AssignExcelHeaderFooterSlot ws, vPos, hPos, hfCode
        End With
        Application.PrintCommunication = True
        On Error GoTo ErrHandler
    Else
        ' Truong hop 2: Tuy chinh sau (An/hien trang bat ky VD 1, 2, 5, 8-10 hoac bat dau tu trang >= 3)
        ' Gan nhan so trang trong suot font Times New Roman vao dung mep Tren/Duoi - Trai/Giua/Phai cua tung trang duoc hien!
        If Not dataRng Is Nothing Then
            StampCustomPageTagsOnSheet ws, dataRng, vPos, hPos, fmtStyle, startPhysPage, offsetVal, filterMode, pageDict
        End If
    End If

    EndFastMode ws
    Rin_MsgBox Uni("\u0110\u00E3 \u00E1p d\u1EE5ng \u0111\u00E1nh d\u1EA5u trang tu\u1EF3 ch\u1EC9nh cho trang t\u00EDnh [") & ws.Name & "]!", _
               vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i \u0111\u00E1nh s\u1ED1 trang Excel: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub ClearAllExcelPageNumbers(ByVal ws As Worksheet)
    Dim i As Long
    On Error Resume Next
    Application.PrintCommunication = False
    With ws.PageSetup
        .LeftHeader = "": .CenterHeader = "": .RightHeader = ""
        .LeftFooter = "": .CenterFooter = "": .RightFooter = ""
        .FirstPageNumber = xlAutomatic
        .DifferentFirstPageHeaderFooter = False
    End With
    Application.PrintCommunication = True

    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).AlternativeText = PAGENUM_SHAPE_TAG Then
            ws.Shapes(i).Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Private Function BuildExcelNativeHfString(ByVal fmtStyle As Long) As String
    Dim fontPrefix As String
    fontPrefix = "&""Times New Roman,Regular""&11"
    Select Case fmtStyle
        Case 1: BuildExcelNativeHfString = fontPrefix & "Trang &P"
        Case 2: BuildExcelNativeHfString = fontPrefix & "Trang &P/&N"
        Case 3: BuildExcelNativeHfString = fontPrefix & "- &P -"
        Case Else: BuildExcelNativeHfString = fontPrefix & "&P"
    End Select
End Function

Private Sub AssignExcelHeaderFooterSlot(ByVal ws As Worksheet, ByVal vPos As Long, ByVal hPos As Long, ByVal codeStr As String)
    With ws.PageSetup
        If vPos = 0 Then
            If hPos = 0 Then .LeftHeader = codeStr
            If hPos = 1 Then .CenterHeader = codeStr
            If hPos = 2 Then .RightHeader = codeStr
        Else
            If hPos = 0 Then .LeftFooter = codeStr
            If hPos = 1 Then .CenterFooter = codeStr
            If hPos = 2 Then .RightFooter = codeStr
        End If
    End With
End Sub

Private Sub StampCustomPageTagsOnSheet(ByVal ws As Worksheet, ByVal dataRng As Range, _
                                       ByVal vPos As Long, ByVal hPos As Long, ByVal fmtStyle As Long, _
                                       ByVal startPhysPage As Long, ByVal offsetVal As Long, _
                                       ByVal filterMode As Long, ByVal pageDict As Object)
    Dim pbCount As Long, totalPages As Long, p As Long
    Dim pStartRow As Long, pEndRow As Long
    Dim fRow As Long, lRow As Long
    Dim leftX As Double, widthW As Double, topY As Double
    Dim boxW As Double, boxH As Double, posX As Double
    Dim dispNum As Long, dispTot As Long
    Dim labelTxt As String
    Dim shp As Shape

    On Error Resume Next
    ' Bat tam PageBreakPreview hoac kich hoat HPageBreaks de Excel tinh chinh xac ngat trang
    Application.PrintCommunication = True
    pbCount = GetHPageBreakCountSafe(ws)
    totalPages = pbCount + 1

    fRow = dataRng.Row
    lRow = dataRng.Row + dataRng.Rows.Count - 1
    leftX = dataRng.Left
    widthW = dataRng.Width
    boxW = 110#
    boxH = 18#
    If boxW > widthW * 0.45 Then boxW = widthW * 0.45

    dispTot = totalPages + offsetVal
    If dispTot < 1 Then dispTot = totalPages

    For p = 1 To totalPages
        If p = 1 Then
            pStartRow = fRow
        Else
            pStartRow = GetHPageBreakRowSafe(ws, p - 1)
        End If
        If p <= pbCount Then
            pEndRow = GetHPageBreakRowSafe(ws, p) - 1
        Else
            pEndRow = lRow
        End If

        If pStartRow > 0 And pEndRow >= pStartRow Then
            If Rin_ShouldShowPageNumber(p, startPhysPage, filterMode, pageDict) Then
                dispNum = p + offsetVal
                If dispNum < 1 Then dispNum = 1
                Select Case fmtStyle
                    Case 1: labelTxt = "Trang " & CStr(dispNum)
                    Case 2: labelTxt = "Trang " & CStr(dispNum) & "/" & CStr(dispTot)
                    Case 3: labelTxt = "- " & CStr(dispNum) & " -"
                    Case Else: labelTxt = CStr(dispNum)
                End Select

                Select Case hPos
                    Case 0: posX = leftX + 2#
                    Case 2: posX = leftX + widthW - boxW - 2#
                    Case Else: posX = leftX + (widthW - boxW) / 2#
                End Select

                If vPos = 0 Then
                    topY = ws.Rows(pStartRow).Top + 1#
                Else
                    topY = ws.Rows(pEndRow).Top + ws.Rows(pEndRow).Height - boxH - 1#
                End If
                If topY < 0# Then topY = 0#

                Set shp = ws.Shapes.AddTextbox(1, posX, topY, boxW, boxH) ' msoTextOrientationHorizontal = 1
                If Not shp Is Nothing Then
                    shp.AlternativeText = PAGENUM_SHAPE_TAG
                    shp.Fill.Visible = 0      ' msoFalse (trong suot)
                    shp.Line.Visible = 0      ' msoFalse (khong vien)
                    shp.Placement = xlMove
                    With shp.TextFrame2
                        .MarginLeft = 2: .MarginRight = 2: .MarginTop = 0: .MarginBottom = 0
                        .WordWrap = 0
                        .TextRange.Text = labelTxt
                        .TextRange.Font.Name = RINFIX_DEFAULT_FONT
                        .TextRange.Font.Size = 10
                        If hPos = 0 Then .TextRange.ParagraphFormat.Alignment = 1 ' msoAlignLeft
                        If hPos = 1 Then .TextRange.ParagraphFormat.Alignment = 2 ' msoAlignCenter
                        If hPos = 2 Then .TextRange.ParagraphFormat.Alignment = 3 ' msoAlignRight
                    End With
                End If
            End If
        End If
    Next p
    On Error GoTo 0
End Sub

' ==============================================================================
' 8. CAC CHUC NANG CONG CU RIENG LE TREN RIBBON EXCEL
' ==============================================================================

Public Sub Run_CenterCell()
    Dim ws As Worksheet, rng As Range
    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a!"), vbExclamation, SUB_APP_NAME: Exit Sub
    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    On Error GoTo ErrHandler
    BeginFastMode ws
    With rng
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ApplySmartAutoFitRangeFast rng
    EndFastMode ws
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i C\u0103n Gi\u1EEFa \u00D4: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_JustifyCell()
    Dim ws As Worksheet, rng As Range
    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a!"), vbExclamation, SUB_APP_NAME: Exit Sub
    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    On Error GoTo ErrHandler
    BeginFastMode ws
    With rng
        .HorizontalAlignment = xlJustify
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ApplySmartAutoFitRangeFast rng
    EndFastMode ws
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i D\u00E0n Ch\u1EEF \u0110\u1EC1u: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_SmartAutoFit()
    Dim ws As Worksheet, rng As Range
    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a!"), vbExclamation, SUB_APP_NAME: Exit Sub
    Set rng = GetTargetRange(ws)
    If rng Is Nothing Then Exit Sub

    On Error GoTo ErrHandler
    BeginFastMode ws
    ApplySmartAutoFitRangeFast rng
    EndFastMode ws
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i Kh\u1EDBp Chi\u1EC1u Cao: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_FitOnePageWide()
    Dim ws As Worksheet, dataRng As Range
    If Not ValidateActiveSheet(ws) Then Exit Sub
    Set dataRng = GetRealUsedRange(ws)
    If dataRng Is Nothing Then Exit Sub

    On Error GoTo ErrHandler
    BeginFastMode ws
    ApplyFitOnePageWide ws, dataRng
    EndFastMode ws
    On Error Resume Next: ActiveWindow.View = xlPageBreakPreview: On Error GoTo 0
    Rin_MsgBox Uni("\u0110\u00E3 Fix Nh\u1EA3y C\u1ED9t: To\u00E0n b\u1ED9 b\u1EA3ng v\u1EEBa kh\u00EDt 1 trang ngang v\u00E0 c\u0103n gi\u1EEFa khi in!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i Fix Nh\u1EA3y C\u1ED9t: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_SplitOverflowRows()
    Dim ws As Worksheet, targetWs As Worksheet
    Dim ansCopy As Long, splitCount As Long

    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a!"), vbExclamation, SUB_APP_NAME: Exit Sub

    ansCopy = Rin_MsgBox(Uni("T\u1EF1 th\u00EAm d\u00F2ng cho c\u1EA5u h\u00ECnh d\u00E0i & t\u00E1ch d\u00F2ng tr\u00E0n trang.\nB\u1EA1n c\u00F3 mu\u1ED1n t\u1EA1o b\u1EA3n sao sheet '_InAn' tr\u01B0\u1EDBc khi t\u00E1ch kh\u00F4ng?"), _
                         vbQuestion + vbYesNoCancel, SUB_APP_NAME)
    If ansCopy = vbCancel Then Exit Sub

    If ansCopy = vbYes Then
        If ActiveWorkbook.ProtectStructure Then
            Rin_MsgBox Uni("Workbook \u0111ang b\u1ECB kh\u00F3a c\u1EA5u tr\u00FAc!"), vbExclamation, SUB_APP_NAME
            Exit Sub
        End If
        Set targetWs = DuplicateSheetForPrint(ws)
        If targetWs Is Nothing Then Exit Sub
    Else
        Set targetWs = ws
    End If

    On Error GoTo ErrHandler
    BeginFastMode targetWs
    splitCount = SplitSuperLongRowsInSheet(targetWs)
    Dim dataRng As Range
    Set dataRng = GetRealUsedRange(targetWs)
    If Not dataRng Is Nothing Then
        ApplySmartAutoFitRangeFast dataRng
        ApplyFitOnePageWide targetWs, dataRng
        splitCount = splitCount + ExecuteSplitOverflow(targetWs)
    End If
    EndFastMode targetWs

    targetWs.Activate
    On Error Resume Next: ActiveWindow.View = xlPageBreakPreview: On Error GoTo 0
    Rin_MsgBox Uni("Ho\u00E0n t\u1EA5t! S\u1ED1 d\u00F2ng ph\u1EE5 \u0111\u00E3 t\u1EF1 th\u00EAm & t\u00E1ch n\u1ED1i ti\u1EBFp: ") & splitCount, vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode targetWs
    Rin_MsgBox Uni("L\u1ED7i T\u00E1ch D\u00F2ng: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_BalancePages()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub
    If ws.ProtectContents Then Rin_MsgBox Uni("Sheet \u0111ang b\u1ECB kh\u00F3a!"), vbExclamation, SUB_APP_NAME: Exit Sub

    On Error GoTo ErrHandler
    BeginFastMode ws
    ApplyBalancePages ws, True
    EndFastMode ws
    Rin_MsgBox Uni("\u0110\u00E3 ph\u00E2n b\u1ED5 v\u00E0 d\u00E0n \u0111\u1EC1u kho\u1EA3ng tr\u1ED1ng cho m\u1ECDi trang in!"), vbInformation, SUB_APP_NAME
    Exit Sub
ErrHandler:
    EndFastMode ws
    Rin_MsgBox Uni("L\u1ED7i D\u00E0n \u0110\u1EC1u Trang: ") & Err.Description, vbCritical, SUB_APP_NAME
End Sub

Public Sub Run_PrintPreview()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub
    On Error Resume Next
    ws.PrintPreview
End Sub

Public Sub Run_ResetLayout()
    Dim ws As Worksheet
    If Not ValidateActiveSheet(ws) Then Exit Sub
    On Error Resume Next
    ws.ResetAllPageBreaks
    ws.PageSetup.PrintArea = ""
    ws.PageSetup.Zoom = 100
    ClearAllExcelPageNumbers ws
    ActiveWindow.View = xlNormalView
    On Error GoTo 0
    Rin_MsgBox Uni("\u0110\u00E3 kh\u00F4i ph\u1EE5c ng\u1EAFt trang v\u00E0 ch\u1EBF \u0111\u1ED9 xem m\u1EB7c \u0111\u1ECBnh!"), vbInformation, SUB_APP_NAME
End Sub

Public Sub Run_ShowHelp()
    Dim msg As String
    msg = Rin_AppTitle(SUB_APP_NAME) & " - " & Uni("H\u01AF\u1EDANG D\u1AAAN NHANH") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Uni("1. Fix To\u00E0n B\u1ED9 (Ctrl+Shift+F): T\u1EF1 th\u00EAm d\u00F2ng c\u1EA5u h\u00ECnh d\u00E0i + D\u00E0n \u0111\u1EC1u trang + C\u0103n \u1EA3nh.") & vbCrLf & _
          Uni("2. D\u00E0n \u0110\u1EC1u 1 Trang: Gom g\u1ECDn v\u00E0 d\u00E0n \u0111\u1EC1u n\u1ED9i dung k\u00EDn trong 1 trang duy nh\u1EA5t.") & vbCrLf & _
          Uni("3. \u0110\u1ED3ng B\u1ED9 Font TNR: Chuy\u1EC3n sang Times New Roman (gi\u1EEF nguy\u00EAn c\u00F4ng th\u1EE9c & \u0111\u1ECBnh d\u1EA1ng).") & vbCrLf & _
          Uni("4. Chu\u1EA9n H\u00F3a \u1EA2nh: Qu\u00E9t to\u00E0n b\u1ED9 \u1EA3nh n\u1EB1m v\u1EEBa g\u1ECDn ch\u00EDnh gi\u1EEFa \u00F4, kh\u00F4ng m\u00F3p m\u00E9o.") & vbCrLf & _
          Uni("5. Ch\u00EDnh T\u1EA3 Ti\u1EBFng Vi\u1EC7t: B\u1EA3ng nh\u1ECF t\u00EDch m\u0169i t\u00EAn t\u1EDBi t\u1EEBng \u00F4/t\u1EEB l\u1ED7i \u0111\u1EC3 s\u1EEDa th\u1EE7 c\u00F4ng.") & vbCrLf & _
          Uni("6. \u0110\u00E1nh S\u1ED1 Trang: Tu\u1EF3 ch\u1ECDn Tr\u00EAn/D\u01B0\u1EDBi, Tr\u00E1i/Gi\u1EEFa/Ph\u1EA3i, \u1EA8n/Hi\u1EC7n trang & Trang b\u1EAFt \u0111\u1EA7u.") & vbCrLf & _
          Uni("7. C\u1EADp Nh\u1EADt Tool: T\u1EF1 \u0111\u1ED9ng li\u00EAn k\u1EBFt t\u1EA3i b\u1EA3n m\u1EDBi tr\u1EF1c ti\u1EBFp t\u1EEB GitHub.") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Rin_CopyrightText()
    Rin_MsgBox msg, vbInformation, SUB_APP_NAME
End Sub

' ==============================================================================
' 9. HAM TIEN ICH AN TOAN & FAST MODE CHONG TREO UI
' ==============================================================================

Public Sub SafeSetCellText(ByVal targetCell As Range, ByVal txt As String)
    Dim c0 As String
    If Len(txt) > 0 Then
        c0 = Left$(txt, 1)
        If c0 = "=" Or c0 = "+" Or c0 = "-" Or c0 = "@" Or c0 = "'" Then
            targetCell.Value = "'" & txt
            Exit Sub
        End If
    End If
    targetCell.Value = txt
End Sub

Public Function GetCellTextSafe(ByVal cell As Range) As String
    On Error Resume Next
    If IsError(cell.Value) Or IsEmpty(cell.Value) Then
        GetCellTextSafe = ""
    Else
        GetCellTextSafe = CStr(cell.Value)
    End If
    On Error GoTo 0
End Function

Private Function RowHasVerticalMerge(ByVal ws As Worksheet, ByVal r As Long, _
                                     ByVal fCol As Long, ByVal lCol As Long) As Boolean
    Dim c As Long
    For c = fCol To lCol
        If ws.Cells(r, c).MergeCells Then
            If ws.Cells(r, c).MergeArea.Rows.Count > 1 Then
                RowHasVerticalMerge = True
                Exit Function
            End If
        End If
    Next c
End Function

Private Sub CopyHorizontalMerges(ByVal ws As Worksheet, ByVal srcRow As Long, _
                                 ByVal dstRow As Long, ByVal fCol As Long, ByVal lCol As Long)
    Dim c As Long, ma As Range
    c = fCol
    Do While c <= lCol
        If ws.Cells(srcRow, c).MergeCells Then
            Set ma = ws.Cells(srcRow, c).MergeArea
            If ma.Rows.Count = 1 And ma.Columns.Count > 1 Then
                ws.Range(ws.Cells(dstRow, ma.Column), ws.Cells(dstRow, ma.Column + ma.Columns.Count - 1)).Merge
                c = ma.Column + ma.Columns.Count
            Else
                c = c + 1
            End If
        Else
            c = c + 1
        End If
    Loop
End Sub

Private Function GetHPageBreakCountSafe(ByVal ws As Worksheet) As Long
    On Error Resume Next
    GetHPageBreakCountSafe = ws.HPageBreaks.Count
    If Err.Number <> 0 Then GetHPageBreakCountSafe = 0
    On Error GoTo 0
End Function

Private Function GetHPageBreakRowSafe(ByVal ws As Worksheet, ByVal idx As Long) As Long
    On Error Resume Next
    If idx < 1 Or idx > ws.HPageBreaks.Count Then Exit Function
    GetHPageBreakRowSafe = ws.HPageBreaks(idx).Location.Row
    If Err.Number <> 0 Then GetHPageBreakRowSafe = 0
    On Error GoTo 0
End Function

Public Function ValidateActiveSheet(ByRef ws As Worksheet) As Boolean
    If ActiveWorkbook Is Nothing Then
        Rin_MsgBox Uni("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u1EC7p Excel tr\u01B0\u1EDBc khi s\u1EED d\u1EE5ng!"), vbExclamation, SUB_APP_NAME
        Exit Function
    End If
    If Not TypeOf ActiveSheet Is Worksheet Then
        Rin_MsgBox Uni("Ch\u1EE9c n\u0103ng ch\u1EC9 \u00E1p d\u1EE5ng tr\u00EAn trang t\u00EDnh (Worksheet)!"), vbExclamation, SUB_APP_NAME
        Exit Function
    End If
    Set ws = ActiveSheet
    ValidateActiveSheet = True
End Function

Public Function GetTargetRange(ByVal ws As Worksheet) As Range
    Dim realRng As Range
    Set realRng = GetRealUsedRange(ws)
    If realRng Is Nothing Then Exit Function
    If TypeOf Selection Is Range Then
        If Selection.Cells.CountLarge = 1 Then
            Set GetTargetRange = realRng
        Else
            Set GetTargetRange = Application.Intersect(Selection, realRng)
            If GetTargetRange Is Nothing Then Set GetTargetRange = realRng
        End If
    Else
        Set GetTargetRange = realRng
    End If
End Function

Public Function GetRealUsedRange(ByVal ws As Worksheet) As Range
    Dim lastCellR As Range, lastCellC As Range
    Dim firstRow As Long, firstCol As Long
    On Error Resume Next
    Set lastCellR = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                                  LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    Set lastCellC = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                                  LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If lastCellR Is Nothing Or lastCellC Is Nothing Then Exit Function
    firstRow = ws.UsedRange.Row
    firstCol = ws.UsedRange.Column
    If firstRow > lastCellR.Row Then firstRow = 1
    If firstCol > lastCellC.Column Then firstCol = 1
    Set GetRealUsedRange = ws.Range(ws.Cells(firstRow, firstCol), ws.Cells(lastCellR.Row, lastCellC.Column))
End Function

Private Function DuplicateSheetForPrint(ByVal srcWs As Worksheet) As Worksheet
    Dim baseName As String, newName As String, idx As Long
    On Error GoTo ErrCopy
    srcWs.Copy After:=srcWs
    Set DuplicateSheetForPrint = ActiveSheet
    baseName = Left$(srcWs.Name, 24) & "_InAn"
    newName = baseName
    idx = 1
    Do While SheetExists(ActiveWorkbook, newName)
        idx = idx + 1
        newName = Left$(srcWs.Name, 22) & "_InAn" & idx
    Loop
    DuplicateSheetForPrint.Name = newName
    Exit Function
ErrCopy:
    Set DuplicateSheetForPrint = Nothing
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal sName As String) As Boolean
    Dim s As Object
    For Each s In wb.Sheets
        If LCase$(s.Name) = LCase$(sName) Then
            SheetExists = True
            Exit Function
        End If
    Next s
End Function

Public Sub BeginFastMode(ByVal ws As Worksheet)
    If mFastModeActive Then Exit Sub
    On Error Resume Next
    mPrevScreen = Application.ScreenUpdating
    mPrevEvents = Application.EnableEvents
    mPrevCalc = Application.Calculation
    If Not ActiveWindow Is Nothing Then
        mPrevView = ActiveWindow.View
        If mPrevView <> xlNormalView Then ActiveWindow.View = xlNormalView
    End If
    If Not ws Is Nothing Then ws.DisplayPageBreaks = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    mFastModeActive = True
    On Error GoTo 0
End Sub

Public Sub EndFastMode(ByVal ws As Worksheet)
    If Not mFastModeActive Then Exit Sub
    On Error Resume Next
    If mPrevView <> 0 And Not ActiveWindow Is Nothing Then
        If ActiveWindow.View <> mPrevView Then ActiveWindow.View = mPrevView
    End If
    Application.Calculation = IIf(mPrevCalc = 0, xlCalculationAutomatic, mPrevCalc)
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    mFastModeActive = False
    On Error GoTo 0
End Sub
