Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim one As Double
    Dim s As String
    one = 1
    s = CStr(one / 3) & "," & CStr(2 * one / 3) & "," & CStr(one / 30) & "," & CStr(0.1 + 0.2)
    s = s & "," & CStr(0.0001) & "," & CStr(0.00000015) & "," & CStr(123456789012345#) & "," & CStr(1E+15)
    s = s & "," & CStr(-1.5E+300) & "," & CStr(0.5)
    Probe = CStr(VarType(s)) & "|" & s
End Function
