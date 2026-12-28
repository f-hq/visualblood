Attribute VB_Name = "Case"
Option Explicit

Private Function TakeByValLong(ByVal x As Long) As Long
    TakeByValLong = x
End Function

Public Function Probe() As String
    Dim e As Variant
    e = CVErr(2042)
    Dim parts(1 To 12) As String
    Dim d As Double, l As Long, b As Boolean, a(1 To 3) As Long
    Dim r As Long, s As String

    On Error Resume Next
    Err.Clear: d = e: parts(1) = "dbl=" & Err.Number & "(" & d & ")"
    Err.Clear: l = e: parts(2) = "lng=" & Err.Number & "(" & l & ")"
    Err.Clear: b = e: parts(3) = "bool=" & Err.Number & "(" & CStr(b) & ")"
    Err.Clear: r = TakeByValLong(e): parts(4) = "byval=" & Err.Number & "(" & r & ")"
    Err.Clear: r = a(e): parts(5) = "idx=" & Err.Number & "(" & r & ")"
    Err.Clear
    Dim branch As String: branch = "none"
    If e Then branch = "then" Else branch = "else"
    parts(6) = "if=" & Err.Number & "(" & branch & ")"
    Err.Clear: d = Sqr(e): parts(7) = "sqr=" & Err.Number
    Err.Clear: s = Left$(e, 1): parts(8) = "left=" & Err.Number
    Err.Clear: s = Format$(e, "0"): parts(9) = "fmt=" & Err.Number
    Err.Clear: l = CLng(e): parts(10) = "clng=" & l & "(" & Err.Number & ")"
    Err.Clear: d = CDbl(e): parts(11) = "cdbl=" & d & "(" & Err.Number & ")"
    Err.Clear: b = CBool(e): parts(12) = "cbool=" & CStr(b) & "(" & Err.Number & ")"
    On Error GoTo 0

    Probe = "8|" & Join(parts, "|")
End Function
