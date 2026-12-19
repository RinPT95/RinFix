VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsWordAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' RINWORD FIX v2.0.0 - APPLICATION EVENTS LISTENER
' [LOCKED & VERIFIED] - Tang 2: Bat su kien mo file Word (ke ca file tai ve)
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Public WithEvents App As Word.Application

Private Sub App_NewDocument(ByVal Doc As Document)
    On Error Resume Next
    Word_ApplyDefaultFontToNewDoc Doc
    On Error GoTo 0
End Sub

Private Sub App_DocumentOpen(ByVal Doc As Document)
    On Error Resume Next
    Word_CheckAndPromptFontSync Doc
    On Error GoTo 0
End Sub

Private Sub App_WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
    ' Ho tro file tai tu Internet vua thoat che do Protected View (Enable Editing)
    On Error Resume Next
    Word_CheckAndPromptFontSync Doc
    On Error GoTo 0
End Sub
