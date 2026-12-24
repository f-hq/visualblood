Attribute VB_Name = "Case"
Option Explicit

Private Sub IncrementByVal(ByVal n As Long)
    n = n + 1
End Sub

Public Function Probe() As String
    Dim n As Long
    n = 10
    Call IncrementByVal(n)
    Probe = CStr(VarType(n)) & "|" & CStr(n)
End Function
