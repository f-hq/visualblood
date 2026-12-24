Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = CStr(VarType(VarType(1))) & "," & CStr(VarType(Len("ab"))) & "," & CStr(VarType(InStr("ab", "b")))
    s = s & "," & CStr(VarType(Abs(-3))) & "," & CStr(VarType(Int(2.5))) & "," & CStr(VarType(Sgn(-2.5)))
    On Error Resume Next
    s = s & "," & CStr(VarType(Int(200) * 200))
    s = s & "," & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
