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
    Dim i As Long
    v = Rnd(-1)
    For i = 1 To 5
        s = s & Rnd & " "
    Next i
    s = s & Rnd(0) & " " & Rnd(0) & " " & Rnd(5) & " " & Rnd() & " | "
    For Each x In Array(-2, -1.5, -100000, -0.1)
        s = s & Rnd(x) & " " & Rnd & " "
    Next x
    s = s & "| "
    For Each x In Array(0, 1, 42, 1.5, -7, 123456789, 0.1, "3")
        v = Rnd(-1)
        Randomize x
        s = s & CDbl(Rnd) * 16777216 & " "
    Next x
    Randomize 5
    s = s & Rnd & " " & Int(Rnd * 6) + 1 & " " & Rnd * 100 & " " & VarType(Rnd) & TypeName(Rnd()) & " "
    On Error Resume Next
    v = Rnd("a"): s = s & Failure()
    v = Rnd(Null): s = s & Failure()
    Randomize "x": s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
