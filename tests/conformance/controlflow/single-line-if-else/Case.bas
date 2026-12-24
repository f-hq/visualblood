Attribute VB_Name = "Case"
Option Explicit

Private Function Pick(ByVal x As Long) As Long
    Dim r As Long
    If x > 0 Then r = 1 Else r = 2
    Pick = r
End Function

Public Function Probe() As String
    Dim s As String
    s = CStr(Pick(5)) & "," & CStr(Pick(-1))
    Probe = CStr(VarType(s)) & "|" & s
End Function
