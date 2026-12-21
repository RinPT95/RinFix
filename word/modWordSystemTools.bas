Attribute VB_Name = "modWordSystemTools"
Option Explicit

' ==============================================================================
' RinWord Fix v3.1.1 - Thiet Lap He Thong Office & Don Macro (.DOCM -> .DOCX)
'   - 100% Native VBA (0 tep .ps1 roi, 0 cua so den, 0 dong nen dau hai cham)
' ==============================================================================

Private Const MSO_FOLDER_PICKER As Long = 4
Private Const MSO_SEC_FORCE_DISABLE As Long = 3
Private Const WD_FORMAT_XML_DOC As Long = 12

Public Sub Ribbon_SysDocND30(control As IRibbonControl)
    WordSys_FormatCurrentDocND30
End Sub

Public Sub Ribbon_SysOfficeAll(control As IRibbonControl)
    WordSys_AutoSetupOfficeAll
End Sub

Public Sub Ribbon_DeepCleanDocm(control As IRibbonControl)
    WordSys_DeepCleanDocmToDocx
End Sub

Public Sub WordSys_FormatCurrentDocND30()
    Dim doc As Document
    Dim sec As Section

    If Documents.Count = 0 Then
        MsgBoxUni Unesc("Vui l\u00F2ng m\u1EDF t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc khi \u00E1p d\u1EE5ng \u0111\u1ECBnh d\u1EA1ng chu\u1EA9n!"), 48, APP_NAME
        Exit Sub
    End If
    Set doc = ActiveDocument

    On Error GoTo ErrFmt
    Application.UndoRecord.StartCustomRecord "RinWord Fix - Chuan ND30 A4"
    Application.ScreenUpdating = False

    For Each sec In doc.Sections
        With sec.PageSetup
            .PageWidth = Application.CentimetersToPoints(21#)
            .PageHeight = Application.CentimetersToPoints(29.7)
            .LeftMargin = Application.CentimetersToPoints(3#)
            .RightMargin = Application.CentimetersToPoints(2#)
            .TopMargin = Application.CentimetersToPoints(2#)
            .BottomMargin = Application.CentimetersToPoints(2#)
        End With
    Next sec

    With doc.Styles("Normal")
        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .ParagraphFormat.LineSpacingRule = 5
        .ParagraphFormat.LineSpacing = Application.LinesToPoints(1.15)
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 6
    End With

    On Error Resume Next
    Application.Options.CheckSpellingAsYouType = False
    Application.Options.CheckGrammarAsYouType = False
    doc.ShowSpellingErrors = False
    doc.ShowGrammaticalErrors = False
    On Error GoTo 0

    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    MsgBoxUni _
        Unesc("\u0110\u00E3 thi\u1EBFt l\u1EADp chu\u1EA9n t\u00E0i li\u1EC7u hi\u1EC7n t\u1EA1i:") & vbCrLf & _
        Unesc("\u2022 Kh\u1ED5 gi\u1EA5y A4, l\u1EC1 Tr\u00E1i 3cm - Ph\u1EA3i 2cm - Tr\u00EAn 2cm - D\u01B0\u1EDBi 2cm.") & vbCrLf & _
        Unesc("\u2022 Ph\u00F4ng ch\u1EEF chu\u1EA9n Normal: Times New Roman c\u1EE1 14, gi\u00E3n d\u00F2ng 1.15.") & vbCrLf & _
        Unesc("\u2022 \u0110\u00E3 t\u1EAFt ki\u1EC3m tra ch\u00EDnh t\u1EA3 & g\u1EA1ch ch\u00E2n \u0111\u1ECF (Spelling / Grammar).") & vbCrLf & _
        Unesc("\u2022 Nh\u1EA5n Ctrl + Z n\u1EBFu mu\u1ED1n ho\u00E0n t\u00E1c."), _
        64, Unesc("RinWord Fix - Thi\u1EBFt L\u1EADp T\u00E0i Li\u1EC7u")
    Exit Sub

ErrFmt:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi \u0111\u1ECBnh d\u1EA1ng chu\u1EA9n t\u00E0i li\u1EC7u: ") & Err.Description, 48, APP_NAME
End Sub

Public Sub WordSys_AutoSetupOfficeAll()
    Dim ans As Long
    Dim ansNew As Long
    Dim ntDoc As Document
    Dim regOk As Long

    ans = MsgBoxUni( _
        Unesc("T\u1EF0 \u0110\u1ED8NG THI\u1EBET L\u1EACP CHU\u1EA8N CHO MICROSOFT OFFICE (\u00C1p tr\u1EF1c ti\u1EBFp trong Add-in):") & vbCrLf & vbCrLf & _
        Unesc("\u2022 Word: Kh\u1ED5 A4, Times New Roman 14, gi\u00E3n d\u00F2ng 1.15, l\u1EC1 3-2-2-2 cm (l\u01B0u v\u00E0o Normal.dotm).") & vbCrLf & _
        Unesc("\u2022 Word: T\u1EAFt ki\u1EC3m tra ch\u00EDnh t\u1EA3 & g\u1EA1ch ch\u00E2n \u0111\u1ECF (Spelling / Grammar).") & vbCrLf & _
        Unesc("\u2022 Excel: Font m\u1EB7c \u0111\u1ECBnh Times New Roman c\u1EE1 14.") & vbCrLf & _
        Unesc("\u2022 PowerPoint: T\u1EAFt ki\u1EC3m tra ch\u00EDnh t\u1EA3 (Spell / Grammar check).") & vbCrLf & _
        Unesc("\u2022 T\u1EAFt Protected View & t\u1EAFt Start Screen khi m\u1EDF (Word / Excel / PowerPoint).") & vbCrLf & vbCrLf & _
        Unesc("B\u1EA1n c\u00F3 mu\u1ED1n \u00E1p d\u1EE5ng ngay b\u00E2y gi\u1EDD kh\u00F4ng?"), _
        36, Unesc("RinWord Fix - Thi\u1EBFt L\u1EADp H\u1EC7 Th\u1ED1ng Office"))
    If ans <> 6 Then
        Exit Sub
    End If

    On Error GoTo ErrSetup
    Application.ScreenUpdating = False
    regOk = ApplyOfficeRegistryDefaults()

    On Error Resume Next
    Application.Options.CheckSpellingAsYouType = False
    Application.Options.CheckGrammarAsYouType = False
    Application.Options.CheckGrammarWithSpelling = False
    If Documents.Count > 0 Then
        ActiveDocument.ShowSpellingErrors = False
        ActiveDocument.ShowGrammaticalErrors = False
    End If

    Set ntDoc = Application.NormalTemplate.OpenAsDocument
    If Not ntDoc Is Nothing Then
        With ntDoc.PageSetup
            .PageWidth = Application.CentimetersToPoints(21#)
            .PageHeight = Application.CentimetersToPoints(29.7)
            .LeftMargin = Application.CentimetersToPoints(3#)
            .RightMargin = Application.CentimetersToPoints(2#)
            .TopMargin = Application.CentimetersToPoints(2#)
            .BottomMargin = Application.CentimetersToPoints(2#)
        End With
        With ntDoc.Styles("Normal")
            .Font.Name = "Times New Roman"
            .Font.Size = 14
            .ParagraphFormat.LineSpacingRule = 5
            .ParagraphFormat.LineSpacing = Application.LinesToPoints(1.15)
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 6
        End With
        ntDoc.ShowSpellingErrors = False
        ntDoc.ShowGrammaticalErrors = False
        ntDoc.Save
        ntDoc.Close SaveChanges:=0
    End If
    On Error GoTo ErrSetup

    Application.ScreenUpdating = True
    ansNew = MsgBoxUni( _
        Unesc("\u0110\u00C3 THI\u1EBET L\u1EACP CHU\u1EA8N MICROSOFT OFFICE TH\u00C0NH C\u00D4NG 100%!") & vbCrLf & vbCrLf & _
        Unesc("\u2022 Word Normal.dotm: A4, Times New Roman 14, gi\u00E3n d\u00F2ng 1.15, l\u1EC1 3-2-2-2 cm.") & vbCrLf & _
        Unesc("\u2022 Registry Office (") & regOk & Unesc(" m\u1EE5c): T\u1EAFt Protected View, Start Screen, Excel 14 & PPT.") & vbCrLf & vbCrLf & _
        Unesc("T\u1EA1o ngay 1 t\u00E0i li\u1EC7u Word m\u1EDBi \u0111\u1EC3 ki\u1EC3m tra thi\u1EBFt l\u1EADp v\u1EEBa \u00E1p d\u1EE5ng?"), _
        36, Unesc("RinWord Fix - Ho\u00E0n T\u1EA5t Thi\u1EBFt L\u1EADp Office"))
    If ansNew = 6 Then
        Documents.Add
    End If
    Exit Sub

ErrSetup:
    On Error Resume Next
    If Not ntDoc Is Nothing Then
        ntDoc.Close SaveChanges:=0
    End If
    Application.ScreenUpdating = True
    On Error GoTo 0
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi thi\u1EBFt l\u1EADp chu\u1EA9n Office: ") & Err.Description, 48, APP_NAME
End Sub

Private Function ApplyOfficeRegistryDefaults() As Long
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
    ApplyOfficeRegistryDefaults = cnt
End Function

Public Sub WordSys_DeepCleanDocmToDocx()
    Dim fd As Object
    Dim rootPath As String
    Dim fso As Object
    Dim fileList As Collection
    Dim backupDir As String
    Dim stamp As String
    Dim prevSec As Long
    Dim prevAlerts As Long
    Dim i As Long
    Dim srcPath As String
    Dim okCnt As Long
    Dim errCnt As Long

    On Error GoTo ErrInit
    Set fd = Application.FileDialog(MSO_FOLDER_PICKER)
    fd.Title = "Chon thu muc chua cac tep Word (.docm) can chuyen sach sang .docx"
    If fd.Show <> -1 Then
        Exit Sub
    End If
    rootPath = CStr(fd.SelectedItems(1))
    If Len(rootPath) = 0 Then
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fileList = New Collection
    CollectFilesRecursive fso, rootPath, ".docm", fileList

    If fileList.Count = 0 Then
        MsgBoxUni Unesc("Kh\u00F4ng t\u00ECm th\u1EA5y t\u1EC7p Word (.docm) n\u00E0o trong th\u01B0 m\u1EE5c:") & vbCrLf & rootPath, 64, APP_NAME
        Exit Sub
    End If

    If MsgBoxUni( _
        Unesc("T\u00ECm th\u1EA5y ") & fileList.Count & Unesc(" t\u1EC7p .DOCM trong th\u01B0 m\u1EE5c \u0111\u00E3 ch\u1ECDn (\u0111\u00E3 lo\u1EA1i tr\u1EEB th\u01B0 m\u1EE5c BACKUP).") & vbCrLf & vbCrLf & _
        Unesc("\u2022 B\u1EA3n g\u1ED1c \u0111\u01B0\u1EE3c sao l\u01B0u an to\u00E0n v\u00E0o BACKUP\\*.docm.BAK (k\u00E8m d\u1EA5u th\u1EDDi gian).") & vbCrLf & _
        Unesc("\u2022 X\u00F3a s\u1EA1ch VBA Macro, ActiveX Controls & l\u01B0u th\u00E0nh t\u1EC7p .DOCX s\u1EA1ch.") & vbCrLf & vbCrLf & _
        Unesc("B\u1EAFt \u0111\u1EA7u x\u1EED l\u00FD ngay b\u00E2y gi\u1EDD?"), _
        36, Unesc("RinWord Fix - X\u1EED L\u00FD Word (.DOCM -> .DOCX)")) <> 6 Then
        Exit Sub
    End If

    backupDir = fso.BuildPath(rootPath, "BACKUP")
    If Not fso.FolderExists(backupDir) Then
        fso.CreateFolder backupDir
    End If
    stamp = Format$(Now, "yyyymmdd_hhnnss")

    prevSec = Application.AutomationSecurity
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrRun
    Application.AutomationSecurity = MSO_SEC_FORCE_DISABLE
    Application.DisplayAlerts = 0
    Application.ScreenUpdating = False

    okCnt = 0
    errCnt = 0
    For i = 1 To fileList.Count
        srcPath = CStr(fileList(i))
        Application.StatusBar = "RinWord Fix: Dang xu ly (" & i & "/" & fileList.Count & ") " & fso.GetFileName(srcPath)
        DoEvents
        If ConvertSingleDocmToDocx(fso, srcPath, backupDir, stamp) Then
            okCnt = okCnt + 1
        Else
            errCnt = errCnt + 1
        End If
    Next i

    Application.StatusBar = ""
    Application.ScreenUpdating = True
    Application.DisplayAlerts = prevAlerts
    Application.AutomationSecurity = prevSec

    MsgBoxUni _
        Unesc("HO\u00C0N T\u1EA4T X\u1EEC L\u00DD WORD (.DOCM -> .DOCX)!") & vbCrLf & vbCrLf & _
        Unesc("\u2022 Th\u00E0nh c\u00F4ng: ") & okCnt & Unesc(" t\u1EC7p .DOCX s\u1EA1ch (0 VBA / 0 ActiveX).") & vbCrLf & _
        Unesc("\u2022 L\u1ED7i / b\u1ECF qua: ") & errCnt & Unesc(" t\u1EC7p.") & vbCrLf & _
        Unesc("\u2022 B\u1EA3n sao g\u1ED1c \u0111\u01B0\u1EE3c gi\u1EEF an to\u00E0n t\u1EA1i: ") & backupDir, _
        64, Unesc("RinWord Fix - Ho\u00E0n T\u1EA5t")
    Exit Sub

ErrRun:
    On Error Resume Next
    Application.StatusBar = ""
    Application.ScreenUpdating = True
    Application.DisplayAlerts = prevAlerts
    Application.AutomationSecurity = prevSec
    On Error GoTo 0
ErrInit:
    MsgBoxUni Unesc("C\u00F3 l\u1ED7i khi x\u1EED l\u00FD chuy\u1EC3n \u0111\u1ED5i .DOCM -> .DOCX: ") & Err.Description, 48, APP_NAME
End Sub

Private Function ConvertSingleDocmToDocx(ByVal fso As Object, ByVal srcPath As String, _
                                         ByVal backupDir As String, ByVal stamp As String) As Boolean
    Dim doc As Document
    Dim bakPath As String
    Dim outBase As String
    Dim outPath As String
    Dim idx As Long
    Dim i As Long

    On Error GoTo ErrOne
    bakPath = fso.BuildPath(backupDir, fso.GetFileName(srcPath) & "." & stamp & ".BAK")
    fso.CopyFile srcPath, bakPath, True

    outBase = fso.BuildPath(fso.GetParentFolderName(srcPath), fso.GetBaseName(srcPath))
    outPath = outBase & ".docx"
    idx = 1
    Do While fso.FileExists(outPath)
        outPath = outBase & "_clean" & CStr(idx) & ".docx"
        idx = idx + 1
    Loop

    Set doc = Documents.Open(FileName:=srcPath, ConfirmConversions:=False, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    If doc Is Nothing Then
        Exit Function
    End If

    On Error Resume Next
    For i = doc.InlineShapes.Count To 1 Step -1
        If doc.InlineShapes(i).Type = 5 Then
            doc.InlineShapes(i).Delete
        End If
    Next i
    On Error GoTo ErrOne

    doc.SaveAs2 FileName:=outPath, FileFormat:=WD_FORMAT_XML_DOC, AddToRecentFiles:=False
    doc.Close SaveChanges:=0
    Set doc = Nothing
    ConvertSingleDocmToDocx = fso.FileExists(outPath)
    Exit Function

ErrOne:
    On Error Resume Next
    If Not doc Is Nothing Then
        doc.Close SaveChanges:=0
    End If
    On Error GoTo 0
    ConvertSingleDocmToDocx = False
End Function

Private Sub CollectFilesRecursive(ByVal fso As Object, ByVal folderPath As String, _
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
            CollectFilesRecursive fso, subFld.Path, targetExt, outList
        End If
    Next subFld
    On Error GoTo 0
End Sub
