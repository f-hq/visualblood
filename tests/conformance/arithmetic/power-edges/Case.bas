Attribute VB_Name = "Case"
Option Explicit

Private Function PowText(ByVal a As Double, ByVal b As Double) As String
    Dim r As Double
    On Error Resume Next
    r = a ^ b
    PowText = CStr(r) & "/" & CStr(Err.Number)
End Function

Public Function Probe() As String
    Dim s As String
    s = PowText(0, 0) & "," & PowText(0, -1) & "," & PowText(-8, 0.5) & "," & PowText(-2, 3) & "," & PowText(10, 400)
    Probe = CStr(VarType(s)) & "|" & s
End Function
