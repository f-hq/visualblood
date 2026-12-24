Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Private Sub Add(ByRef n As Long)
    n = n + 100
End Sub

Public Function Probe() As String
    Dim s As String
    Dim a(1 To 3, 2 To 4) As Long
    Dim c(-1 To 1, 5) As String
    Dim big(1, 1, 1, 1, 1, 1, 1, 1) As Integer
    Dim i As Long
    Dim j As Long
    Dim x As Long
    For i = 1 To 3
        For j = 2 To 4
            a(i, j) = i * 10 + j
        Next j
    Next i
    Add a(2, 3)
    a(3, 4) = a(3, 4) + a(1, 2) * 2
    s = a(1, 2) & "," & a(2, 3) & "," & a(3, 4) & " "
    s = s & LBound(a) & UBound(a) & LBound(a, 1) & LBound(a, 2) & UBound(a, 2) & " "
    c(-1, 0) = "p": c(1, 5) = "q": c(0, 2.5) = "r"
    s = s & c(-1, 0) & c(1, 5) & c("0", 2) & "[" & c(0, 0) & "] "
    big(1, 0, 1, 0, 1, 0, 1, 1) = 7
    s = s & big(1, 0, 1, 0, 1, 0, 1, 1) & big(0, 0, 0, 0, 0, 0, 0, 0) & UBound(big, 8) & " "
    On Error Resume Next
    i = 4
    x = a(i, 2): s = s & Failure()
    x = a(1, 1): s = s & Failure()
    x = UBound(a, 3): s = s & Failure()
    x = LBound(a, 0): s = s & Failure()
    a(0, 2) = 1: s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
