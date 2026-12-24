Attribute VB_Name = "Case"
Option Explicit

Private Sub AddBoth(ByRef a As Long, ByRef b As Long)
    a = a + 1
    b = b + a
End Sub

Public Function Probe() As String
    Dim n As Long
    n = 10
    Call AddBoth(n, n)
    Probe = CStr(VarType(n)) & "|" & CStr(n)
End Function
