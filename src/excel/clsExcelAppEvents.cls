VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsExcelAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' RINEXCEL FIX v2.0.0 - APPLICATION EVENTS LISTENER
' [LOCKED & VERIFIED] - Tang 2: Bat su kien mo file Excel (ke ca file tai ve)
' Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
' ==============================================================================

Public WithEvents App As Excel.Application

Private Sub App_NewWorkbook(ByVal Wb As Workbook)
    On Error Resume Next
    Excel_ApplyDefaultFontToNewWb Wb
    On Error GoTo 0
End Sub

Private Sub App_WorkbookOpen(ByVal Wb As Workbook)
    On Error Resume Next
    Excel_CheckAndPromptFontSync Wb
    On Error GoTo 0
End Sub

Private Sub App_WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
    ' Bat ca truong hop tep tai tu Internet vua bam Enable Editing thoat Protected View
    On Error Resume Next
    Excel_CheckAndPromptFontSync Wb
    On Error GoTo 0
End Sub
