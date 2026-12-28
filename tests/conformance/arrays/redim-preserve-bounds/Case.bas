Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(1 To 2, 1 To 3)
    a(1, 1) = 11: a(1, 2) = 12: a(1, 3) = 13
    a(2, 1) = 21: a(2, 2) = 22: a(2, 3) = 23
    ReDim Preserve a(1 To 2, 1 To 4)
    a(2, 4) = 24
    Dim s As String
    s = a(1, 1) & "," & a(2, 3) & "," & a(2, 4) & "," & a(1, 4)
    ReDim Preserve a(1 To 2, 1 To 2)
    s = s & "|" & UBound(a, 2) & ":" & a(2, 2)
    On Error Resume Next
    ReDim Preserve a(1 To 3, 1 To 2)
    s = s & "|E" & Err.Number: Err.Clear
    ReDim Preserve a(1 To 2, 0 To 2)
    s = s & "|E" & Err.Number: Err.Clear
    Dim b() As Long
    ReDim b(1 To 3)
    b(1) = 7: b(2) = 8: b(3) = 9
    ReDim Preserve b(0 To 3)
    s = s & "|E" & Err.Number: Err.Clear
    ReDim Preserve b(1 To 5)
    s = s & "|" & LBound(b) & ":" & UBound(b) & ":" & b(3)
    Probe = s
End Function
