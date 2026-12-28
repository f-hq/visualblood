VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CMultiSub"
Option Explicit

Private WithEvents src As CMultiEmit
Public Name As String
Public Delta As Long
Public SetCancel As Boolean
Public Seen As String

Public Sub Attach(ByVal e As CMultiEmit)
    Set src = e
End Sub

Public Sub Detach()
    Set src = Nothing
End Sub

Private Sub src_Changed(ByVal tag As String, ByRef val As Long, ByRef cancel As Boolean)
    Seen = Seen & tag & "(" & val & "," & CStr(cancel) & ");"
    val = val + Delta
    If SetCancel Then cancel = True
End Sub
