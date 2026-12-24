Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    Dim x As Variant
    For Each x In Array(0, 1, -0.3, 0.5, 2, 100, 12345.678)
        s = s & Sin(x) & " " & Cos(x) & " " & Atn(x) & " "
    Next x
    s = s & Tan(1) & " " & Tan(-0.3) & " " & Log(10) & " " & Log(2) & " " & Log(0.001) & " " & Exp(1) & " " & Exp(-1.5) & " " & Exp(10) & " " & Exp(709) & " " & Exp(-750) & " "
    s = s & Sin("1") & " " & Exp(Empty) & VarType(Sin(1)) & VarType(Exp(0)) & " "
    On Error Resume Next
    v = Log(0): s = s & Failure()
    v = Log(-1): s = s & Failure()
    v = Exp(710): s = s & Failure()
    v = Sin(1E+20): s = s & Failure()
    v = Cos(Null): s = s & Failure()
    v = Tan("x"): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
