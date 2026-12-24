Attribute VB_Name = "Case"
Option Explicit
Option Base 1

Public Function Probe() As String
    Dim a(3) As Long
    Dim s As String
    s = CStr(LBound(a)) & "," & CStr(UBound(a))
    Probe = CStr(VarType(s)) & "|" & s
End Function
