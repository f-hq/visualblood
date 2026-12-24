Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    Dim s As String
    ReDim a(1 To 3)
    a(1) = 10
    a(2) = 20
    a(3) = 30
    ReDim Preserve a(1 To 5)
    a(5) = 50
    s = CStr(a(1)) & "," & CStr(a(2)) & "," & CStr(a(3)) & "," & CStr(a(4)) & "," & CStr(a(5))
    Probe = CStr(VarType(s)) & "|" & s
End Function
