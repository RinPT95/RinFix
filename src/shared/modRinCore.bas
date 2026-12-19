Attribute VB_Name = "modRinCore"
Option Explicit

' ==============================================================================
' RINFIX SUITE v2.0.0 - CORE MODULE (SHARED BETWEEN WORD & EXCEL)
' [LOCKED & VERIFIED] - Tang 1: Core / Constants / Unicode / Config / Updater
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

#If VBA7 Then
    Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
        ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
        ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
#Else
    Private Declare Function MessageBoxW Lib "user32" ( _
        ByVal hWnd As Long, ByVal lpText As Long, _
        ByVal lpCaption As Long, ByVal uType As Long) As Long
    Private Declare Function GetActiveWindow Lib "user32" () As Long
#End If

Public Const RINFIX_VERSION As String = "2.0.0"
Public Const RINFIX_DEFAULT_FONT As String = "Times New Roman"
Public Const RINFIX_GITHUB_REPO As String = "RinPT95/RinFix"
Public Const RINFIX_GITHUB_API_LATEST As String = "https://api.github.com/repos/RinPT95/RinFix/releases/latest"
Public Const RINFIX_GITHUB_RAW_VERSION As String = "https://raw.githubusercontent.com/RinPT95/RinFix/main/VERSION"
Public Const RINFIX_REG_APP As String = "RinFix"
Public Const RINFIX_REG_SEC As String = "Config"

' Chuoi Ban quyen chuan Unicode: (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
Public Function Rin_CopyrightText() As String
    Rin_CopyrightText = Uni("\u00A9 Ti\u1EBFn Ph\u1EA1m - BQLDA \u0110TXD C\u00F4ng tr\u00ECnh N\u00F4ng nghi\u1EC7p TP \u0110\u1ED3ng Nai")
End Function

Public Function Rin_AppTitle(ByVal subApp As String) As String
    Rin_AppTitle = subApp & " v" & RINFIX_VERSION
End Function

' ==============================================================================
' 1. UNICODE DECODER (\uXXXX -> UTF-16 BSTR) & UNICODE MESSAGEBOX
'    Giu ma nguon .bas 100% 7-bit ASCII de khong bao gio loi font VBE tren moi PC
' ==============================================================================

Public Function Uni(ByVal esc As String) As String
    Dim pos As Long, startPos As Long
    Dim outStr As String, hexCode As String

    pos = InStr(1, esc, "\u", vbBinaryCompare)
    If pos = 0 Then
        Uni = esc
        Exit Function
    End If

    startPos = 1
    outStr = ""
    Do While pos > 0
        If pos > startPos Then
            outStr = outStr & Mid$(esc, startPos, pos - startPos)
        End If
        If pos + 5 <= Len(esc) Then
            hexCode = Mid$(esc, pos + 2, 4)
            If IsHex4(hexCode) Then
                outStr = outStr & ChrW$(CLng("&H" & hexCode & "&"))
                startPos = pos + 6
            Else
                outStr = outStr & "\u"
                startPos = pos + 2
            End If
        Else
            outStr = outStr & Mid$(esc, pos)
            startPos = Len(esc) + 1
            Exit Do
        End If
        pos = InStr(startPos, esc, "\u", vbBinaryCompare)
    Loop
    If startPos <= Len(esc) Then outStr = outStr & Mid$(esc, startPos)
    Uni = outStr
End Function

Private Function IsHex4(ByVal s As String) As Boolean
    Dim i As Long, ch As Integer
    If Len(s) <> 4 Then Exit Function
    For i = 1 To 4
        ch = Asc(Mid$(s, i, 1))
        If Not ((ch >= 48 And ch <= 57) Or (ch >= 65 And ch <= 70) Or (ch >= 97 And ch <= 102)) Then
            Exit Function
        End If
    Next i
    IsHex4 = True
End Function

Public Function Rin_MsgBox(ByVal txt As String, Optional ByVal flags As Long = vbInformation, _
                           Optional ByVal subApp As String = "RinFix Suite") As Long
    Dim fullTitle As String
    fullTitle = Rin_AppTitle(subApp)
    Rin_MsgBox = MessageBoxW(GetActiveWindow(), StrPtr(txt), StrPtr(fullTitle), flags)
End Function

' ==============================================================================
' 2. QUAN LY CAU HINH NGUOI DUNG (HKCU\Software\VB and VBA Program Settings\RinFix)
' ==============================================================================

Public Function Rin_GetAutoFontPromptEnabled() As Boolean
    Dim v As String
    v = GetSetting(RINFIX_REG_APP, RINFIX_REG_SEC, "AutoFontPrompt", "1")
    Rin_GetAutoFontPromptEnabled = (v <> "0")
End Function

Public Sub Rin_SetAutoFontPromptEnabled(ByVal enabled As Boolean)
    SaveSetting RINFIX_REG_APP, RINFIX_REG_SEC, "AutoFontPrompt", IIf(enabled, "1", "0")
End Sub

Public Sub Rin_ToggleAutoFontPrompt(ByVal subApp As String)
    Dim curState As Boolean
    Dim msg As String
    curState = Not Rin_GetAutoFontPromptEnabled()
    Rin_SetAutoFontPromptEnabled curState
    If curState Then
        msg = Uni("\u0110\u00E3 B\u1EACT ch\u1EBF \u0111\u1ED9 ki\u1EC3m tra & h\u1ECFi \u0111\u1ED3ng b\u1ED9 font Times New Roman m\u1ED7i khi m\u1EDF t\u1EC7p!")
    Else
        msg = Uni("\u0110\u00E3 T\u1EAET ch\u1EBF \u0111\u1ED9 t\u1EF1 h\u1ECFi \u0111\u1ED3ng b\u1ED9 font khi m\u1EDF t\u1EC7p.\n(B\u1EA1n v\u1EABn c\u00F3 th\u1EC3 b\u1EA5m n\u00FAt '\u0110\u1ED3ng B\u1ED9 Font TNR' tr\u00EAn thanh c\u00F4ng c\u1EE5 b\u1EA5t c\u1EE9 l\u00FAc n\u00E0o.)")
    End If
    msg = Replace(msg, "\n", vbCrLf)
    Rin_MsgBox msg, vbInformation, subApp
End Sub

Public Function Rin_GetCustomUpdateUrl() As String
    Rin_GetCustomUpdateUrl = Trim$(GetSetting(RINFIX_REG_APP, RINFIX_REG_SEC, "CustomUpdateUrl", ""))
End Function

' ==============================================================================
' 3. PHAN TICH DANH SACH TRANG TUY CHON (VD: "1, 2, 5, 8-10")
' ==============================================================================

Public Function Rin_ParsePageSet(ByVal expr As String, ByVal maxGuard As Long) As Object
    Dim dict As Object
    Dim parts() As String
    Dim dashParts() As String
    Dim i As Long, p As Long, pStart As Long, pEnd As Long
    Dim tok As String

    Set dict = CreateObject("Scripting.Dictionary")
    expr = Trim$(Replace(Replace(expr, ";", ","), " ", ""))
    If Len(expr) = 0 Then
        Set Rin_ParsePageSet = dict
        Exit Function
    End If

    If maxGuard < 1 Then maxGuard = 5000
    parts = Split(expr, ",")
    For i = LBound(parts) To UBound(parts)
        tok = Trim$(parts(i))
        If Len(tok) > 0 Then
            If InStr(1, tok, "-") > 0 Then
                dashParts = Split(tok, "-")
                If UBound(dashParts) = 1 Then
                    If IsNumeric(dashParts(0)) And IsNumeric(dashParts(1)) Then
                        pStart = CLng(dashParts(0))
                        pEnd = CLng(dashParts(1))
                        If pStart > pEnd Then
                            p = pStart: pStart = pEnd: pEnd = p
                        End If
                        If pStart < 1 Then pStart = 1
                        If pEnd > maxGuard Then pEnd = maxGuard
                        For p = pStart To pEnd
                            dict(CStr(p)) = True
                        Next p
                    End If
                End If
            ElseIf IsNumeric(tok) Then
                p = CLng(tok)
                If p >= 1 And p <= maxGuard Then dict(CStr(p)) = True
            End If
        End If
    Next i
    Set Rin_ParsePageSet = dict
End Function

Public Function Rin_ShouldShowPageNumber(ByVal physPage As Long, _
                                         ByVal startFromPhys As Long, _
                                         ByVal filterMode As Long, _
                                         ByVal pageDict As Object) As Boolean
    If physPage < startFromPhys Then
        Rin_ShouldShowPageNumber = False
        Exit Function
    End If
    If filterMode = 1 Then
        ' Khong hien o cac trang chi dinh
        If Not pageDict Is Nothing Then
            If pageDict.Exists(CStr(physPage)) Then
                Rin_ShouldShowPageNumber = False
                Exit Function
            End If
        End If
    ElseIf filterMode = 2 Then
        ' Chi hien o cac trang chi dinh
        If pageDict Is Nothing Then
            Rin_ShouldShowPageNumber = False
            Exit Function
        ElseIf Not pageDict.Exists(CStr(physPage)) Then
            Rin_ShouldShowPageNumber = False
            Exit Function
        End If
    End If
    Rin_ShouldShowPageNumber = True
End Function

' ==============================================================================
' 4. CO CHE AUTO-UPDATE TRUC TIEP TU GITHUB / HTTP SERVER
' ==============================================================================

Public Sub Rin_TriggerSilentStartupUpdateCheck()
    Dim todayStr As String, lastStr As String
    Dim updaterScript As String
    Dim fso As Object, wsh As Object

    On Error Resume Next
    todayStr = Format$(Date, "yyyy-mm-dd")
    lastStr = GetSetting(RINFIX_REG_APP, RINFIX_REG_SEC, "LastUpdateCheckDate", "")
    If lastStr = todayStr Then Exit Sub
    SaveSetting RINFIX_REG_APP, RINFIX_REG_SEC, "LastUpdateCheckDate", todayStr

    updaterScript = Environ$("LOCALAPPDATA") & "\RinFix\tools\Update_RinFix.ps1"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(updaterScript) Then
        Set wsh = CreateObject("WScript.Shell")
        wsh.Run "powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File """ & updaterScript & """ -SilentNotify", 0, False
    End If
    On Error GoTo 0
End Sub

Public Sub Rin_CheckAndRunUpdateInteractive(ByVal subApp As String)
    Dim remoteVer As String, downloadUrl As String, notes As String
    Dim ok As Boolean, cmp As Long
    Dim msg As String, ans As Long
    Dim updaterScript As String
    Dim fso As Object, wsh As Object

    ok = FetchLatestVersionInfo(remoteVer, downloadUrl, notes)
    If Not ok Then
        msg = Uni("Kh\u00F4ng th\u1EC3 k\u1EBFt n\u1ED1i t\u1EDBi m\u00E1y ch\u1EE7 GitHub Update (") & RINFIX_GITHUB_REPO & Uni(").\n") & _
              Uni("Vui l\u00F2ng ki\u1EC3m tra k\u1EBFt n\u1ED1i Internet ho\u1EB7c xem trang ph\u00E1t h\u00E0nh ch\u00EDnh th\u1EE9c.\n\n") & _
              Uni("Phi\u00EAn b\u1EA3n hi\u1EC7n t\u1EA1i: v") & RINFIX_VERSION & vbCrLf & Rin_CopyrightText()
        msg = Replace(msg, "\n", vbCrLf)
        Rin_MsgBox msg, vbExclamation, subApp
        Exit Sub
    End If

    cmp = CompareSemVer(remoteVer, RINFIX_VERSION)
    If cmp <= 0 Then
        msg = Uni("B\u1EA1n \u0111ang s\u1EED d\u1EE5ng phi\u00EAn b\u1EA3n m\u1EDBi nh\u1EA5t (v") & RINFIX_VERSION & ")!" & vbCrLf & vbCrLf & _
              Rin_CopyrightText()
        Rin_MsgBox msg, vbInformation, subApp
        Exit Sub
    End If

    msg = Uni("Ph\u00E1t hi\u1EC7n b\u1EA3n c\u1EADp nh\u1EADt m\u1EDBi tr\u00EAn GitHub!") & vbCrLf & _
          Uni("- Phi\u00EAn b\u1EA3n hi\u1EC7n t\u1EA1i: v") & RINFIX_VERSION & vbCrLf & _
          Uni("- Phi\u00EAn b\u1EA3n m\u1EDBi: v") & remoteVer & vbCrLf
    If Len(notes) > 0 Then
        msg = msg & vbCrLf & Uni("N\u1ED9i dung c\u1EADp nh\u1EADt:") & vbCrLf & notes & vbCrLf
    End If
    msg = msg & vbCrLf & Uni("B\u1EA1n c\u00F3 mu\u1ED1n t\u1EF1 \u0111\u1ED9ng t\u1EA3i v\u00E0 c\u1EADp nh\u1EADt tr\u1EF1c ti\u1EBFp ngay b\u00E2y gi\u1EDD kh\u00F4ng?\n(Vui l\u00F2ng l\u01B0u t\u00E0i li\u1EC7u \u0111ang m\u1EDF tr\u01B0\u1EDBc khi b\u1EA5m YES)")
    msg = Replace(msg, "\n", vbCrLf)

    ans = Rin_MsgBox(msg, vbQuestion + vbYesNo, subApp)
    If ans <> vbYes Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set wsh = CreateObject("WScript.Shell")
    updaterScript = Environ$("LOCALAPPDATA") & "\RinFix\tools\Update_RinFix.ps1"

    If fso.FileExists(updaterScript) Then
        wsh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & updaterScript & """ -ForceUpdate", 1, False
    Else
        wsh.Run "https://github.com/" & RINFIX_GITHUB_REPO & "/releases/latest", 1, False
    End If
End Sub

Private Function FetchLatestVersionInfo(ByRef outVer As String, ByRef outUrl As String, ByRef outNotes As String) As Boolean
    Dim customUrl As String
    Dim body As String

    customUrl = Rin_GetCustomUpdateUrl()
    If Len(customUrl) > 5 Then
        body = HttpGetTextFast(customUrl)
        If ParseJsonVersionManifest(body, outVer, outUrl, outNotes) Then
            FetchLatestVersionInfo = True
            Exit Function
        End If
    End If

    ' Thu GitHub Releases API truoc
    body = HttpGetTextFast(RINFIX_GITHUB_API_LATEST)
    If ParseGitHubReleaseJson(body, outVer, outUrl, outNotes) Then
        FetchLatestVersionInfo = True
        Exit Function
    End If

    ' Fallback doc raw VERSION tren nhanh main
    body = Trim$(HttpGetTextFast(RINFIX_GITHUB_RAW_VERSION))
    If Len(body) > 0 And Len(body) <= 20 Then
        body = Replace(Replace(body, vbCr, ""), vbLf, "")
        If Left$(LCase$(body), 1) = "v" Then body = Mid$(body, 2)
        If IsValidSemVer(body) Then
            outVer = body
            outUrl = "https://github.com/" & RINFIX_GITHUB_REPO & "/releases/latest/download/RinFix_Suite_Setup.zip"
            outNotes = ""
            FetchLatestVersionInfo = True
        End If
    End If
End Function

Private Function HttpGetTextFast(ByVal url As String) As String
    Dim http As Object
    On Error Resume Next
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If http Is Nothing Then Set http = CreateObject("MSXML2.XMLHTTP")
    If http Is Nothing Then Exit Function
    http.setTimeouts 2000, 2000, 3000, 3000
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "RinFix-Updater/" & RINFIX_VERSION
    http.setRequestHeader "Accept", "application/json"
    http.send
    If Err.Number = 0 Then
        If http.Status >= 200 And http.Status < 300 Then
            HttpGetTextFast = CStr(http.responseText)
        End If
    End If
    On Error GoTo 0
End Function

Private Function ParseJsonVersionManifest(ByVal json As String, ByRef outVer As String, _
                                          ByRef outUrl As String, ByRef outNotes As String) As Boolean
    Dim v As String
    If Len(json) < 10 Then Exit Function
    v = ExtractJsonStringField(json, "version")
    If Left$(LCase$(v), 1) = "v" Then v = Mid$(v, 2)
    If Not IsValidSemVer(v) Then Exit Function
    outVer = v
    outUrl = ExtractJsonStringField(json, "download_url")
    outNotes = ExtractJsonStringField(json, "notes")
    ParseJsonVersionManifest = True
End Function

Private Function ParseGitHubReleaseJson(ByVal json As String, ByRef outVer As String, _
                                        ByRef outUrl As String, ByRef outNotes As String) As Boolean
    Dim tag As String
    If Len(json) < 20 Then Exit Function
    tag = ExtractJsonStringField(json, "tag_name")
    If Left$(LCase$(tag), 1) = "v" Then tag = Mid$(tag, 2)
    If Not IsValidSemVer(tag) Then Exit Function
    outVer = tag
    outUrl = ExtractJsonStringField(json, "browser_download_url")
    If Len(outUrl) = 0 Then
        outUrl = "https://github.com/" & RINFIX_GITHUB_REPO & "/releases/latest"
    End If
    outNotes = Left$(ExtractJsonStringField(json, "name"), 240)
    ParseGitHubReleaseJson = True
End Function

Private Function ExtractJsonStringField(ByVal json As String, ByVal key As String) As String
    Dim pat As String, p1 As Long, p2 As Long, qStart As Long
    pat = """" & key & """"
    p1 = InStr(1, json, pat, vbTextCompare)
    If p1 = 0 Then Exit Function
    p1 = InStr(p1 + Len(pat), json, ":")
    If p1 = 0 Then Exit Function
    qStart = InStr(p1 + 1, json, """")
    If qStart = 0 Then Exit Function
    p2 = qStart + 1
    Do While p2 <= Len(json)
        If Mid$(json, p2, 1) = """" And Mid$(json, p2 - 1, 1) <> "\" Then Exit Do
        p2 = p2 + 1
    Loop
    If p2 > qStart + 1 Then
        ExtractJsonStringField = Replace(Mid$(json, qStart + 1, p2 - qStart - 1), "\n", vbCrLf)
    End If
End Function

Public Function IsValidSemVer(ByVal v As String) As Boolean
    Dim parts() As String, i As Long
    v = Trim$(v)
    If Len(v) = 0 Then Exit Function
    parts = Split(v, ".")
    If UBound(parts) < 1 Or UBound(parts) > 3 Then Exit Function
    For i = LBound(parts) To UBound(parts)
        If Not IsNumeric(parts(i)) Then Exit Function
    Next i
    IsValidSemVer = True
End Function

Public Function CompareSemVer(ByVal v1 As String, ByVal v2 As String) As Long
    Dim p1() As String, p2() As String
    Dim i As Long, n1 As Long, n2 As Long, maxU As Long
    If Left$(LCase$(v1), 1) = "v" Then v1 = Mid$(v1, 2)
    If Left$(LCase$(v2), 1) = "v" Then v2 = Mid$(v2, 2)
    p1 = Split(Trim$(v1), ".")
    p2 = Split(Trim$(v2), ".")
    maxU = IIf(UBound(p1) > UBound(p2), UBound(p1), UBound(p2))
    For i = 0 To maxU
        n1 = 0: n2 = 0
        If i <= UBound(p1) Then If IsNumeric(p1(i)) Then n1 = CLng(p1(i))
        If i <= UBound(p2) Then If IsNumeric(p2(i)) Then n2 = CLng(p2(i))
        If n1 > n2 Then CompareSemVer = 1: Exit Function
        If n1 < n2 Then CompareSemVer = -1: Exit Function
    Next i
    CompareSemVer = 0
End Function

Public Sub Rin_ShowAboutDialog(ByVal subApp As String)
    Dim msg As String
    msg = Rin_AppTitle(subApp) & " - " & Uni("Chu\u1EA9n H\u00F3a B\u1EA3ng Bi\u1EC3u, Ph\u00F4ng Ch\u1EEF & D\u00E0n Trang In") & vbCrLf & _
          "--------------------------------------------------------" & vbCrLf & _
          Uni("B\u1EA3n quy\u1EC1n: ") & Rin_CopyrightText() & vbCrLf & _
          "GitHub Auto-Update: https://github.com/" & RINFIX_GITHUB_REPO & vbCrLf & _
          Uni("Ph\u00F4ng ch\u1EEF m\u1EB7c \u0111\u1ECBnh: ") & RINFIX_DEFAULT_FONT
    Rin_MsgBox msg, vbInformation, subApp
End Sub
