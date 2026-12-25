Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Byte, b As Byte
    Dim v As Variant
    Dim e1 As Long, e2 As Long
    a = 200: b = 100
    On Error Resume Next
    Err.Clear: v = a + b: e1 = Err.Number
    Err.Clear: v = b - a: e2 = Err.Number
    On Error GoTo 0
    Dim r As String
    r = e1 & "," & e2
    v = a + 1%: r = r & "," & VarType(v) & "," & v
    v = a \ b: r = r & "," & VarType(v) & "," & v
    v = a Mod b: r = r & "," & VarType(v) & "," & v
    v = a / b: r = r & "," & VarType(v) & "," & v
    v = a And b: r = r & "," & VarType(v) & "," & v
    v = Not a: r = r & "," & VarType(v) & "," & v
    Probe = "8|" & r
End Function
