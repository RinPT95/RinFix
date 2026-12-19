Attribute VB_Name = "modRinSpellVN"
Option Explicit

' ==============================================================================
' RINFIX SUITE v2.0.0 - VIETNAMESE SPELL & GRAMMAR CHECKER ENGINE (OFFLINE)
' [LOCKED & VERIFIED] - Tang 2: Service / Linguistic Engine (Shared Word & Excel)
' 100% Pure 7-bit ASCII Source - Full UTF-16 Vietnamese Phonotactics at Runtime
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Public Type RinSpellIssue
    LocationLabel As String
    TargetKey As String
    CharOffset As Long
    CharLength As Long
    BadText As String
    Reason As String
    Suggestion As String
End Type

Private mInited As Boolean
Private mVowelBaseMap As Object     ' Dict: CharCode(Long) -> "base|tone" (tone: 0=ngang,1=sac,2=huyen,3=hoi,4=nga,5=nang)
Private mPhraseBad() As String
Private mPhraseGood() As String
Private mPhraseCount As Long
Private mCustomIgnore As Object     ' Dict: lowercase word -> True

' ==============================================================================
' 1. KHOI TAO BANG NGUYEN AM TIENG VIET & TU DIEN CAP TU HANH CHINH - XAY DUNG
' ==============================================================================

Public Sub RinSpell_EnsureInit()
    If mInited Then Exit Sub

    Set mVowelBaseMap = CreateObject("Scripting.Dictionary")
    Set mCustomIgnore = CreateObject("Scripting.Dictionary")

    ' Bang anh xa 12 nguyen am Tieng Viet x 6 thanh dieu (Unicode Dung san NFC)
    ' a: a, a', a`, a?, a~, a.
    RegVowelFamily "a", "a|\u00E1|\u00E0|\u1EA3|\u00E3|\u1EA1"
    ' a(: \u0103
    RegVowelFamily "a(", "\u0103|\u1EAF|\u1EB1|\u1EB3|\u1EB5|\u1EB7"
    ' a^: \u00E2
    RegVowelFamily "a^", "\u00E2|\u1EA5|\u1EA7|\u1EA9|\u1EAB|\u1EAD"
    ' e:
    RegVowelFamily "e", "e|\u00E9|\u00E8|\u1EBB|\u1EBD|\u1EB9"
    ' e^: \u00EA
    RegVowelFamily "e^", "\u00EA|\u1EBF|\u1EC1|\u1EC3|\u1EC5|\u1EC7"
    ' i:
    RegVowelFamily "i", "i|\u00ED|\u00EC|\u1EC9|\u0129|\u1ECB"
    ' o:
    RegVowelFamily "o", "o|\u00F3|\u00F2|\u1ECF|\u00F5|\u1ECD"
    ' o^: \u00F4
    RegVowelFamily "o^", "\u00F4|\u1ED1|\u1ED3|\u1ED5|\u1ED7|\u1ED9"
    ' o+: \u01A1
    RegVowelFamily "o+", "\u01A1|\u1EDB|\u1EDD|\u1EDF|\u1EE1|\u1EE3"
    ' u:
    RegVowelFamily "u", "u|\u00FA|\u00F9|\u1EE7|\u0169|\u1EE5"
    ' u+: \u01B0
    RegVowelFamily "u+", "\u01B0|\u1EE9|\u1EEB|\u1EED|\u1EEF|\u1EF1"
    ' y:
    RegVowelFamily "y", "y|\u00FD|\u1EF3|\u1EF7|\u1EF9|\u1EF5"

    InitConfusionPhrases
    mInited = True
End Sub

Private Sub RegVowelFamily(ByVal baseKey As String, ByVal escList As String)
    Dim decoded As String
    Dim arr() As String
    Dim t As Long, code As Long
    decoded = Uni(escList)
    arr = Split(decoded, "|")
    For t = 0 To UBound(arr)
        If Len(arr(t)) = 1 Then
            code = AscW(arr(t)) And &HFFFF&
            mVowelBaseMap(code) = baseKey & "|" & CStr(t)
        End If
    Next t
End Sub

Private Sub InitConfusionPhrases()
    mPhraseCount = 0
    ReDim mPhraseBad(1 To 90)
    ReDim mPhraseGood(1 To 90)

    ' Nhom 1: Loi s/x, ch/tr, d/gi/r pho bien trong van ban hanh chinh & xay dung
    AddPhrase "b\u1ED5 xung", "b\u1ED5 sung"
    AddPhrase "x\u1EED d\u1EE5ng", "s\u1EED d\u1EE5ng"
    AddPhrase "s\u1EED l\u00FD", "x\u1EED l\u00FD"
    AddPhrase "s\u1EED ph\u1EA1t", "x\u1EED ph\u1EA1t"
    AddPhrase "s\u00E1t nh\u1EADp", "s\u00E1p nh\u1EADp"
    AddPhrase "chu\u1EA9n \u0111o\u00E1n", "ch\u1EA9n \u0111o\u00E1n"
    AddPhrase "th\u0103m quan", "tham quan"
    AddPhrase "x\u00E1c xu\u1EA5t", "x\u00E1c su\u1EA5t"
    AddPhrase "n\u0103ng xu\u1EA5t", "n\u0103ng su\u1EA5t"
    AddPhrase "c\u00F4ng xu\u1EA5t", "c\u00F4ng su\u1EA5t"
    AddPhrase "hi\u1EC7u xu\u1EA5t", "hi\u1EC7u su\u1EA5t"
    AddPhrase "t\u1EA7n xu\u1EA5t", "t\u1EA7n su\u1EA5t"
    AddPhrase "\u00E1p xu\u1EA5t", "\u00E1p su\u1EA5t"
    AddPhrase "l\u00E3i xu\u1EA5t", "l\u00E3i su\u1EA5t"
    AddPhrase "s\u1EA3n su\u1EA5t", "s\u1EA3n xu\u1EA5t"
    AddPhrase "su\u1EA5t s\u1EAFc", "xu\u1EA5t s\u1EAFc"
    AddPhrase "xu\u1EA5t x\u1EAFc", "xu\u1EA5t s\u1EAFc"
    AddPhrase "x\u1EAFp x\u1EBFp", "s\u1EAFp x\u1EBFp"
    AddPhrase "xoay s\u1EDF", "xoay x\u1EDF"
    AddPhrase "c\u1ECD s\u00E1t", "c\u1ECD x\u00E1t"
    AddPhrase "d\u00E0nh gi\u1EADt", "gi\u00E0nh gi\u1EADt"
    AddPhrase "gi\u00E0nh ri\u00EAng", "d\u00E0nh ri\u00EAng"

    ' Nhom 2: Loi dau hoi / dau nga (dac trung Nam Bo & van ban du an)
    AddPhrase "s\u1EEFa ch\u1EEFa", "s\u1EEDa ch\u1EEFa"
    AddPhrase "ch\u1EC9nh s\u1EEFa", "ch\u1EC9nh s\u1EEDa"
    AddPhrase "s\u1EEFa \u0111\u1ED5i", "s\u1EEDa \u0111\u1ED5i"
    AddPhrase "k\u1EF7 thu\u1EADt", "k\u1EF9 thu\u1EADt"
    AddPhrase "k\u1EF7 s\u01B0", "k\u1EF9 s\u01B0"
    AddPhrase "th\u1EABm \u0111\u1ECBnh", "th\u1EA9m \u0111\u1ECBnh"
    AddPhrase "th\u1EABm tra", "th\u1EA9m tra"
    AddPhrase "ki\u1EC5m tra", "ki\u1EC3m tra"
    AddPhrase "ki\u1EC5m \u0111\u1ECBnh", "ki\u1EC3m \u0111\u1ECBnh"
    AddPhrase "ki\u1EC5m nghi\u1EC7m", "ki\u1EC3m nghi\u1EC7m"
    AddPhrase "tri\u1EC5n khai", "tri\u1EC3n khai"
    AddPhrase "ph\u00E1t tri\u1EC5n", "ph\u00E1t tri\u1EC3n"
    AddPhrase "chuy\u1EC5n \u0111\u1ED5i", "chuy\u1EC3n \u0111\u1ED5i"
    AddPhrase "qu\u00E3n l\u00FD", "qu\u1EA3n l\u00FD"
    AddPhrase "t\u1ED7ng h\u1EE3p", "t\u1ED5ng h\u1EE3p"
    AddPhrase "b\u1ED7 sung", "b\u1ED5 sung"
    AddPhrase "h\u1ED5 tr\u1EE3", "h\u1ED7 tr\u1EE3"
    AddPhrase "\u0111\u00E3m b\u1EA3o", "\u0111\u1EA3m b\u1EA3o"
    AddPhrase "b\u00E3o \u0111\u1EA3m", "b\u1EA3o \u0111\u1EA3m"
    AddPhrase "b\u00E3o d\u01B0\u1EE1ng", "b\u1EA3o d\u01B0\u1EE1ng"
    AddPhrase "b\u00E3o h\u00E0nh", "b\u1EA3o h\u00E0nh"
    AddPhrase "ti\u00EAu chu\u1EABn", "ti\u00EAu chu\u1EA9n"
    AddPhrase "bi\u00EAn b\u00E3n", "bi\u00EAn b\u1EA3n"
    AddPhrase "b\u00E3n v\u1EBD", "b\u1EA3n v\u1EBD"
    AddPhrase "k\u1EBFt qu\u00E3", "k\u1EBFt qu\u1EA3"
    AddPhrase "hi\u1EC7u qu\u00E3", "hi\u1EC7u qu\u1EA3"
    AddPhrase "kh\u1EABn tr\u01B0\u01A1ng", "kh\u1EA9n tr\u01B0\u01A1ng"
    AddPhrase "c\u1EABn th\u1EADn", "c\u1EA9n th\u1EADn"
    AddPhrase "ch\u1EB7t ch\u1EBB", "ch\u1EB7t ch\u1EBD"
    AddPhrase "gi\u00E3m gi\u00E1", "gi\u1EA3m gi\u00E1"

    ' Nhom 3: Loi phu am cuoi c/t, n/ng trong BQLDA & Ho so cong trinh
    AddPhrase "h\u1EA1n m\u1EE5c", "h\u1EA1ng m\u1EE5c"
    AddPhrase "b\u00E0ng giao", "b\u00E0n giao"
    AddPhrase "ch\u1EAFt ch\u1EAFn", "ch\u1EAFc ch\u1EAFn"
    AddPhrase "v\u1EEFng ch\u1EAFt", "v\u1EEFng ch\u1EAFc"
    AddPhrase "kh\u1EAFt ph\u1EE5c", "kh\u1EAFc ph\u1EE5c"
    AddPhrase "b\u1EAFc bu\u1ED9c", "b\u1EAFt bu\u1ED9c"
    AddPhrase "li\u00EAng k\u1EBFt", "li\u00EAn k\u1EBFt"
    AddPhrase "r\u00F5 r\u00E0n", "r\u00F5 r\u00E0ng"
    AddPhrase "s\u1EB5n s\u00E0n", "s\u1EB5n s\u00E0ng"
    AddPhrase "d\u1EC5 d\u00E0n", "d\u1EC5 d\u00E0ng"
    AddPhrase "ngi\u1EC7m thu", "nghi\u1EC7m thu"
    AddPhrase "ngi\u00EAn c\u1EE9u", "nghi\u00EAn c\u1EE9u"
    AddPhrase "ngi\u00EAm t\u00FAc", "nghi\u00EAm t\u00FAc"
    AddPhrase "ngh\u00E0nh", "ng\u00E0nh"

    ReDim Preserve mPhraseBad(1 To mPhraseCount)
    ReDim Preserve mPhraseGood(1 To mPhraseCount)
End Sub

Private Sub AddPhrase(ByVal badEsc As String, ByVal goodEsc As String)
    mPhraseCount = mPhraseCount + 1
    mPhraseBad(mPhraseCount) = Uni(badEsc)
    mPhraseGood(mPhraseCount) = Uni(goodEsc)
End Sub

Public Sub RinSpell_IgnoreWord(ByVal w As String)
    RinSpell_EnsureInit
    w = LCase$(Trim$(w))
    If Len(w) > 0 Then mCustomIgnore(w) = True
End Sub

' ==============================================================================
' 2. QUET VAN BAN -> TRA VE DANH SACH LOI CHINH TA & NGU PHAP
' ==============================================================================

Public Sub RinSpell_ScanTextBlock(ByVal textBlock As String, _
                                  ByVal locationLabel As String, _
                                  ByVal targetKey As String, _
                                  ByRef issues() As RinSpellIssue, _
                                  ByRef issueCount As Long, _
                                  Optional ByVal maxIssues As Long = 300)
    Dim n As Long, i As Long
    Dim wStart As Long, wLen As Long
    Dim rawWord As String, reason As String, suggest As String
    Dim prevWordLower As String, prevWordEnd As Long
    Dim betweenTxt As String

    RinSpell_EnsureInit
    If issueCount >= maxIssues Then Exit Sub
    n = Len(textBlock)
    If n < 2 Then Exit Sub

    ' 2.1. Kiem tra khoang trang sai truoc dau cau (" ,", " .", " ;", " :", " !", " ?")
    ScanPunctuationSpacing textBlock, locationLabel, targetKey, issues, issueCount, maxIssues
    If issueCount >= maxIssues Then Exit Sub

    ' 2.2. Kiem tra cap tu sai chinh ta ngu canh
    ScanConfusionPhrases textBlock, locationLabel, targetKey, issues, issueCount, maxIssues
    If issueCount >= maxIssues Then Exit Sub

    ' 2.3. Quet tung tu: Luat am tiet Tieng Viet, Unicode To hop (NFD) & Lap tu
    prevWordLower = ""
    prevWordEnd = 0
    i = 1
    Do While i <= n
        If IsWordChar(Mid$(textBlock, i, 1)) Then
            wStart = i
            Do While i <= n
                If Not IsWordChar(Mid$(textBlock, i, 1)) Then Exit Do
                i = i + 1
            Loop
            wLen = i - wStart
            rawWord = Mid$(textBlock, wStart, wLen)

            If Not mCustomIgnore.Exists(LCase$(rawWord)) Then
                ' Kiem tra lap tu doi vo nghia ("cua cua", "va va", "la la", "trong trong"...)
                If prevWordEnd > 0 And LCase$(rawWord) = prevWordLower Then
                    betweenTxt = Mid$(textBlock, prevWordEnd + 1, wStart - prevWordEnd - 1)
                    If betweenTxt = " " And IsRepeatedStopWord(prevWordLower) Then
                        AppendIssue issues, issueCount, maxIssues, locationLabel, targetKey, _
                                    prevWordEnd - Len(rawWord) + 1, (wStart + wLen - 1) - (prevWordEnd - Len(rawWord)), _
                                    Mid$(textBlock, prevWordEnd - Len(rawWord) + 1, (wStart + wLen - 1) - (prevWordEnd - Len(rawWord))), _
                                    Uni("L\u1EB7p t\u1EEB li\u00EAn ti\u1EBFp"), rawWord
                    End If
                End If

                ' Kiem tra cau truc am tiet Tieng Viet
                If CheckSingleWordVN(rawWord, reason, suggest) Then
                    If Not IsRangeAlreadyFlagged(issues, issueCount, targetKey, wStart, wLen) Then
                        AppendIssue issues, issueCount, maxIssues, locationLabel, targetKey, _
                                    wStart, wLen, rawWord, reason, suggest
                    End If
                End If
            End If

            prevWordLower = LCase$(rawWord)
            prevWordEnd = wStart + wLen - 1
            If issueCount >= maxIssues Then Exit Do
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Sub ScanPunctuationSpacing(ByVal txt As String, ByVal locLbl As String, ByVal tKey As String, _
                                   ByRef issues() As RinSpellIssue, ByRef cnt As Long, ByVal maxCnt As Long)
    Dim puncts As Variant, p As Long, pos As Long, pat As String
    Dim prevCh As String
    puncts = Array(" ,", " .", " ;", " !", " ?")
    For p = LBound(puncts) To UBound(puncts)
        pat = CStr(puncts(p))
        pos = InStr(1, txt, pat, vbBinaryCompare)
        Do While pos > 1 And cnt < maxCnt
            prevCh = Mid$(txt, pos - 1, 1)
            ' Chi bao loi neu truoc khoang trang la chu cai/chu so (tranh "...", "   .")
            If IsWordChar(prevCh) Then
                AppendIssue issues, cnt, maxCnt, locLbl, tKey, pos, 2, pat, _
                            Uni("D\u01B0 kho\u1EA3ng tr\u1EAFng tr\u01B0\u1EDBc d\u1EA5u c\u00E2u"), Right$(pat, 1)
            End If
            pos = InStr(pos + 2, txt, pat, vbBinaryCompare)
        Loop
    Next p
End Sub

Private Sub ScanConfusionPhrases(ByVal txt As String, ByVal locLbl As String, ByVal tKey As String, _
                                 ByRef issues() As RinSpellIssue, ByRef cnt As Long, ByVal maxCnt As Long)
    Dim txtLower As String
    Dim k As Long, pos As Long, bLen As Long
    Dim beforeOk As Boolean, afterOk As Boolean
    Dim origSlice As String

    txtLower = LCase$(txt)
    For k = 1 To mPhraseCount
        If cnt >= maxCnt Then Exit Sub
        bLen = Len(mPhraseBad(k))
        pos = InStr(1, txtLower, mPhraseBad(k), vbBinaryCompare)
        Do While pos > 0 And cnt < maxCnt
            beforeOk = True: afterOk = True
            If pos > 1 Then beforeOk = Not IsWordChar(Mid$(txtLower, pos - 1, 1))
            If pos + bLen <= Len(txtLower) Then afterOk = Not IsWordChar(Mid$(txtLower, pos + bLen, 1))
            If beforeOk And afterOk Then
                origSlice = Mid$(txt, pos, bLen)
                AppendIssue issues, cnt, maxCnt, locLbl, tKey, pos, bLen, origSlice, _
                            Uni("Sai ch\u00EDnh t\u1EA3 t\u1EEB ng\u1EEF"), MatchCaseSuggestion(origSlice, mPhraseGood(k))
            End If
            pos = InStr(pos + bLen, txtLower, mPhraseBad(k), vbBinaryCompare)
        Loop
    Next k
End Sub

' ==============================================================================
' 3. KIEM TRA CAU TRUC AM TIET TIENG VIET (VIETNAMESE PHONOTACTICS)
' ==============================================================================

Public Function CheckSingleWordVN(ByVal wordStr As String, _
                                  ByRef outReason As String, _
                                  ByRef outSuggest As String) As Boolean
    Dim n As Long, i As Long, code As Long
    Dim hasDigit As Boolean, allUpper As Boolean, hasVnChar As Boolean, hasNfd As Boolean
    Dim wLower As String
    Dim onset As String, vowelCluster As String, coda As String
    Dim vStart As Long, vEnd As Long
    Dim maxTone As Long, charTone As Long
    Dim vInfo As String, parts() As String
    Dim firstVowelBase As String

    RinSpell_EnsureInit
    n = Len(wordStr)
    If n < 2 Or n > 15 Then Exit Function

    allUpper = True
    hasDigit = False
    hasVnChar = False
    hasNfd = False

    For i = 1 To n
        code = AscW(Mid$(wordStr, i, 1)) And &HFFFF&
        If code >= 48 And code <= 57 Then hasDigit = True
        If (code >= 97 And code <= 122) Or (code > 127 And Mid$(wordStr, i, 1) = LCase$(Mid$(wordStr, i, 1))) Then
            allUpper = False
        End If
        If code > 127 Then hasVnChar = True
        ' Phat hien dau to hop Unicode NFD (U+0300, U+0301, U+0303, U+0309, U+0323)
        If code = &H300& Or code = &H301& Or code = &H303& Or code = &H309& Or code = &H323& Then
            hasNfd = True
        End If
    Next i

    ' Bo qua ma hieu thiet bi, so lieu va tu viet tat IN HOA (BQLDA, TCVN, IP68, m3...)
    If hasDigit Or (allUpper And n >= 2) Then Exit Function

    If hasNfd Then
        outReason = Uni("L\u1ED7i m\u00E3 Unicode T\u1ED5 h\u1EE3p (d\u1EC5 v\u1EE1 d\u1EA5u khi in)")
        outSuggest = NormalizeNfdWord(wordStr)
        CheckSingleWordVN = True
        Exit Function
    End If

    wLower = LCase$(wordStr)

    ' Neu la tu 100% ASCII khong dau: chi bat loi dinh phim Telex ro rang ("ddang", "dduoc", "coong", "vieetj"...)
    If Not hasVnChar Then
        If Left$(wLower, 2) = "dd" And n >= 3 Then
            outReason = Uni("L\u1ED7i d\u00EDnh ph\u00EDm g\u00F5 Telex (ch\u01B0a ra ch\u1EEF \u0111)")
            outSuggest = MatchCaseSuggestion(wordStr, Uni("\u0111") & Mid$(wLower, 3))
            CheckSingleWordVN = True
        End If
        Exit Function
    End If

    ' Bo qua danh tu rieng Viet hoa chu dau (VD: Dak, Krong, Pleiku) - cac cum tu sai da duoc bat o ScanConfusionPhrases
    If Left$(wordStr, 1) = UCase$(Left$(wordStr, 1)) And Left$(wordStr, 1) <> LCase$(Left$(wordStr, 1)) Then
        Exit Function
    End If

    ' Tu co dau Tieng Viet -> Phan tich [Onset] + [VowelCluster] + [Coda]
    vStart = 0: vEnd = 0: maxTone = 0: firstVowelBase = ""
    For i = 1 To n
        Dim ch As String
        ch = Mid$(wLower, i, 1)
        code = AscW(ch) And &HFFFF&

        ' Xu ly 'qu' va 'gi': 'u' sau 'q' la am dem cua onset 'qu'; 'i' sau 'g' ma theo sau co nguyen am khac la onset 'gi'
        If i = 2 And Left$(wLower, 1) = "q" And ch = "u" And n >= 3 Then
            ' Thuoc onset "qu"
        ElseIf i = 2 And Left$(wLower, 1) = "g" And ch = "i" And n >= 3 And IsVowelChar(Mid$(wLower, 3, 1)) Then
            ' Thuoc onset "gi" (VD: "giao", "giuong", "giup")
        ElseIf mVowelBaseMap.Exists(code) Then
            vInfo = CStr(mVowelBaseMap(code))
            parts = Split(vInfo, "|")
            charTone = CLng(parts(1))
            If charTone > maxTone Then maxTone = charTone
            If vStart = 0 Then
                vStart = i
                firstVowelBase = parts(0)
            ElseIf i > vEnd + 1 Then
                ' Nguyen am bi ngat quang boi phu am o giua (VD: "congtrinh" dinh nhau)
                outReason = Uni("D\u00EDnh t\u1EEB ho\u1EB7c d\u01B0 ph\u1EE5 \u00E2m gi\u1EEFa \u00E2m ti\u1EBFt")
                outSuggest = ""
                CheckSingleWordVN = True
                Exit Function
            End If
            vEnd = i
        End If
    Next i

    If vStart = 0 Then
        outReason = Uni("\u00C2m ti\u1EBFt thi\u1EBFu nguy\u00EAn \u00E2m")
        outSuggest = ""
        CheckSingleWordVN = True
        Exit Function
    End If

    onset = Left$(wLower, vStart - 1)
    vowelCluster = Mid$(wLower, vStart, vEnd - vStart + 1)
    coda = Mid$(wLower, vEnd + 1)

    ' 3.1. Kiem tra Phu am dau hop le trong Tieng Viet
    If Not IsValidVietnameseOnset(onset) Then
        outReason = Uni("Ph\u1EE5 \u00E2m \u0111\u1EA7u kh\u00F4ng h\u1EE3p l\u1EC7 ('") & onset & "')"
        outSuggest = ""
        CheckSingleWordVN = True
        Exit Function
    End If

    ' 3.2. Luat chinh ta c/k, g/gh, ng/ngh
    If (onset = "c" Or onset = "g" Or onset = "ng") And _
       (firstVowelBase = "e" Or firstVowelBase = "e^" Or (firstVowelBase = "i" And onset <> "g")) Then
        Dim fixedOnset As String
        If onset = "c" Then fixedOnset = "k"
        If onset = "g" Then fixedOnset = "gh"
        If onset = "ng" Then fixedOnset = "ngh"
        outReason = Uni("Sai quy t\u1EAFc ch\u00EDnh t\u1EA3 '") & onset & Uni("' tr\u01B0\u1EDBc i/e/\u00EA")
        outSuggest = MatchCaseSuggestion(wordStr, fixedOnset & Mid$(wLower, vStart))
        CheckSingleWordVN = True
        Exit Function
    End If

    If (onset = "k" Or onset = "gh" Or onset = "ngh") And _
       (firstVowelBase = "a" Or firstVowelBase = "a(" Or firstVowelBase = "a^" Or _
        firstVowelBase = "o" Or firstVowelBase = "o^" Or firstVowelBase = "o+" Or _
        firstVowelBase = "u" Or firstVowelBase = "u+") Then
        Dim fixedOnset2 As String
        If onset = "k" Then fixedOnset2 = "c"
        If onset = "gh" Then fixedOnset2 = "g"
        If onset = "ngh" Then fixedOnset2 = "ng"
        outReason = Uni("Sai quy t\u1EAFc ch\u00EDnh t\u1EA3 '") & onset & Uni("' tr\u01B0\u1EDBc a/o/\u00F4/\u01A1/u/\u01B0")
        outSuggest = MatchCaseSuggestion(wordStr, fixedOnset2 & Mid$(wLower, vStart))
        CheckSingleWordVN = True
        Exit Function
    End If

    ' 3.3. Kiem tra Phu am cuoi hop le (chi cho phep: "", c, ch, m, n, ng, nh, p, t)
    If Not IsValidVietnameseCoda(coda) Then
        outReason = Uni("Ph\u1EE5 \u00E2m cu\u1ED1i sai ho\u1EB7c d\u01B0 ph\u00EDm g\u00F5 ('") & coda & "')"
        If Len(coda) >= 2 And IsValidVietnameseCoda(Left$(coda, Len(coda) - 1)) Then
            outSuggest = Left$(wordStr, Len(wordStr) - 1)
        ElseIf Len(coda) = 1 Then
            outSuggest = Left$(wordStr, Len(wordStr) - 1)
        Else
            outSuggest = ""
        End If
        CheckSingleWordVN = True
        Exit Function
    End If

    ' 3.4. Luat Thanh dieu voi phu am cuoi tac (c, ch, p, t -> CHI di voi Sac(1) hoac Nang(5))
    If coda = "c" Or coda = "ch" Or coda = "p" Or coda = "t" Then
        If maxTone <> 1 And maxTone <> 5 Then
            outReason = Uni("\u00C2m cu\u1ED1i '") & coda & Uni("' ch\u1EC9 \u0111i v\u1EDBi d\u1EA5u S\u1EAFc ho\u1EB7c N\u1EB7ng")
            outSuggest = ""
            CheckSingleWordVN = True
            Exit Function
        End If
    End If

    ' 3.5. Kiem tra cum nguyen am qua 3 ky tu (Tieng Viet toi da 3 nguyen am nhu "nghieng", "khuyu", "ngoan")
    If Len(vowelCluster) > 3 Then
        outReason = Uni("C\u1EE5m nguy\u00EAn \u00E2m d\u01B0 k\u00FD t\u1EF1 ('") & vowelCluster & "')"
        outSuggest = ""
        CheckSingleWordVN = True
        Exit Function
    End If
End Function

Private Function IsVowelChar(ByVal ch As String) As Boolean
    Dim code As Long
    If Len(ch) <> 1 Then Exit Function
    code = AscW(ch) And &HFFFF&
    IsVowelChar = mVowelBaseMap.Exists(code)
End Function

Private Function IsValidVietnameseOnset(ByVal onset As String) As Boolean
    Select Case onset
        Case "", "b", "c", "ch", "d", Uni("\u0111"), "g", "gh", "gi", "h", "k", "kh", _
             "l", "m", "n", "ng", "ngh", "nh", "p", "ph", "qu", "r", "s", "t", "th", "tr", "v", "x"
            IsValidVietnameseOnset = True
        Case Else
            IsValidVietnameseOnset = False
    End Select
End Function

Private Function IsValidVietnameseCoda(ByVal coda As String) As Boolean
    Select Case coda
        Case "", "c", "ch", "m", "n", "ng", "nh", "p", "t"
            IsValidVietnameseCoda = True
        Case Else
            IsValidVietnameseCoda = False
    End Select
End Function

Private Function IsRepeatedStopWord(ByVal wLower As String) As Boolean
    Select Case wLower
        Case Uni("c\u1EE7a"), Uni("v\u00E0"), Uni("l\u00E0"), "trong", "cho", _
             Uni("v\u1EDBi"), Uni("c\u00E1c"), Uni("nh\u1EEFng"), Uni("\u0111\u01B0\u1EE3c"), _
             Uni("c\u00F3"), "khi", "theo", "hay", Uni("ho\u1EB7c"), Uni("t\u1EA1i")
            IsRepeatedStopWord = True
    End Select
End Function

' ==============================================================================
' 4. TIEN ICH XU LY CHUOI & CHUAN HOA UNICODE NFD -> NFC
' ==============================================================================

Private Function IsWordChar(ByVal ch As String) As Boolean
    Dim code As Long
    If Len(ch) = 0 Then Exit Function
    code = AscW(ch) And &HFFFF&
    If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Then
        IsWordChar = True
    ElseIf code >= &HC0& And code <= &H1EF9& Then
        IsWordChar = True
    ElseIf code >= &H300& And code <= &H323& Then
        IsWordChar = True
    End If
End Function

Private Function MatchCaseSuggestion(ByVal orig As String, ByVal suggLower As String) As String
    If Len(orig) = 0 Or Len(suggLower) = 0 Then
        MatchCaseSuggestion = suggLower
        Exit Function
    End If
    If orig = UCase$(orig) Then
        MatchCaseSuggestion = UCase$(suggLower)
    ElseIf Left$(orig, 1) = UCase$(Left$(orig, 1)) And Left$(orig, 1) <> LCase$(Left$(orig, 1)) Then
        MatchCaseSuggestion = UCase$(Left$(suggLower, 1)) & Mid$(suggLower, 2)
    Else
        MatchCaseSuggestion = suggLower
    End If
End Function

Private Function NormalizeNfdWord(ByVal s As String) As String
    ' Loai bo ky tu to hop bang cach ghep ve ky tu dung san NFC
    Dim outS As String, i As Long, code As Long, nextCode As Long, toneIdx As Long
    Dim curCh As String, repl As String
    outS = ""
    i = 1
    Do While i <= Len(s)
        curCh = Mid$(s, i, 1)
        If i < Len(s) Then
            nextCode = AscW(Mid$(s, i + 1, 1)) And &HFFFF&
            toneIdx = CombiningCodeToTone(nextCode)
            If toneIdx > 0 Then
                repl = ApplyToneToBaseVowel(curCh, toneIdx)
                If Len(repl) > 0 Then
                    outS = outS & repl
                    i = i + 2
                    GoTo ContinueLoop
                End If
            End If
        End If
        code = AscW(curCh) And &HFFFF&
        If CombiningCodeToTone(code) = 0 Then outS = outS & curCh
        i = i + 1
ContinueLoop:
    Loop
    NormalizeNfdWord = outS
End Function

Private Function CombiningCodeToTone(ByVal c As Long) As Long
    Select Case c
        Case &H301&: CombiningCodeToTone = 1 ' Sac
        Case &H300&: CombiningCodeToTone = 2 ' Huyen
        Case &H309&: CombiningCodeToTone = 3 ' Hoi
        Case &H303&: CombiningCodeToTone = 4 ' Nga
        Case &H323&: CombiningCodeToTone = 5 ' Nang
        Case Else:   CombiningCodeToTone = 0
    End Select
End Function

Private Function ApplyToneToBaseVowel(ByVal baseCh As String, ByVal toneIdx As Long) As String
    Dim isUp As Boolean, lowCh As String, code As Long
    Dim vInfo As String, baseKey As String, k As Variant, parts() As String
    isUp = (baseCh = UCase$(baseCh) And baseCh <> LCase$(baseCh))
    lowCh = LCase$(baseCh)
    code = AscW(lowCh) And &HFFFF&
    If Not mVowelBaseMap.Exists(code) Then Exit Function
    vInfo = CStr(mVowelBaseMap(code))
    baseKey = Split(vInfo, "|")(0)
    For Each k In mVowelBaseMap.Keys
        parts = Split(CStr(mVowelBaseMap(k)), "|")
        If parts(0) = baseKey And CLng(parts(1)) = toneIdx Then
            ApplyToneToBaseVowel = IIf(isUp, UCase$(ChrW$(CLng(k))), ChrW$(CLng(k)))
            Exit Function
        End If
    Next k
End Function

Private Function IsRangeAlreadyFlagged(ByRef issues() As RinSpellIssue, ByVal cnt As Long, _
                                       ByVal tKey As String, ByVal startPos As Long, ByVal lengthVal As Long) As Boolean
    Dim idx As Long, e1 As Long, e2 As Long
    e1 = startPos + lengthVal - 1
    For idx = 1 To cnt
        If issues(idx).TargetKey = tKey Then
            e2 = issues(idx).CharOffset + issues(idx).CharLength - 1
            If Not (e1 < issues(idx).CharOffset Or startPos > e2) Then
                IsRangeAlreadyFlagged = True
                Exit Function
            End If
        End If
    Next idx
End Function

Private Sub AppendIssue(ByRef issues() As RinSpellIssue, ByRef cnt As Long, ByVal maxCnt As Long, _
                        ByVal locLbl As String, ByVal tKey As String, _
                        ByVal startPos As Long, ByVal lengthVal As Long, _
                        ByVal badTxt As String, ByVal reasonTxt As String, ByVal suggTxt As String)
    If cnt >= maxCnt Then Exit Sub
    cnt = cnt + 1
    If cnt = 1 Then
        ReDim issues(1 To 64)
    ElseIf cnt > UBound(issues) Then
        ReDim Preserve issues(1 To UBound(issues) * 2)
    End If
    With issues(cnt)
        .LocationLabel = locLbl
        .TargetKey = tKey
        .CharOffset = startPos
        .CharLength = lengthVal
        .BadText = badTxt
        .Reason = reasonTxt
        .Suggestion = suggTxt
    End With
End Sub
