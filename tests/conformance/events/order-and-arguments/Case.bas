Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim src As New BellSource
    Dim a As New BellEar
    Dim b As New BellEar
    Dim s As String
    BellLog = ""
    src.Name = "S"
    src.Fire 0
    a.Follow src, "a"
    b.Follow src, "b"
    src.Fire 1
    s = CStr(src.AskAll(1)) & " "
    a.Follow src, "a"
    src.Fire 2
    a.Follow Nothing, "a"
    src.Fire 3
    Set b = Nothing
    src.Fire 4
    s = s & BellLog
    Probe = CStr(VarType(s)) & "|" & s
End Function
