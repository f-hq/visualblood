Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Long
    Dim b As Long
    a = -7 Mod 3
    b = 7 Mod -3
    Probe = CStr(VarType(CStr(a) & "," & CStr(b))) & "|" & CStr(a) & "," & CStr(b)
End Function
