Attribute VB_Name = "Case"
Option Explicit

Private Sub Increment(ByRef n As Long)
    n = n + 1
End Sub

Public Function Probe() As String
    Dim n As Long
    n = 10
    Call Increment((n))
    Probe = CStr(VarType(n)) & "|" & CStr(n)
End Function
