Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As Single, s2 As Single
    s1 = 1.5!: s2 = 2.25!
    Dim c1 As Currency, c2 As Currency
    c1 = 10.25@: c2 = 3.5@
    Dim b1 As Byte, b2 As Byte
    b1 = 20: b2 = 5
    Dim dt As Date: dt = DateSerial(2024, 3, 15)
    Dim a As String, b As String
    a = CStr(s1 + s2) & ":" & VarType(s1 + s2) & "|" & CStr(-s1) & ":" & VarType(-s1) & "|" & CStr(c1 + c2) & ":" & VarType(c1 + c2) & "|" & CStr(-c1) & ":" & VarType(-c1)
    b = CStr(b1 + b2) & ":" & VarType(b1 + b2) & "|" & CStr(-b1) & ":" & VarType(-b1) & "|" & Format(dt + 2, "yyyy-mm-dd") & ":" & VarType(dt + 2)
    Probe = "8|" & a & "||" & b
End Function
