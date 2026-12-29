Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(-2 To 0, 1 To 2, 5 To 6)
    a(-2, 1, 5) = 11: a(0, 2, 6) = 99
    ReDim Preserve a(-2 To 0, 1 To 2, 5 To 8)
    a(0, 2, 8) = 77
    Dim r1 As String: r1 = LBound(a, 1) & ".." & UBound(a, 1) & "," & LBound(a, 3) & ".." & UBound(a, 3) & ":" & a(-2, 1, 5) & "," & a(0, 2, 6) & "," & a(0, 2, 8)
    ReDim Preserve a(-2 To 0, 1 To 2, 5 To 5)
    Dim eBad As Long
    On Error Resume Next
    Err.Clear: ReDim Preserve a(-2 To 1, 1 To 2, 5 To 5): eBad = Err.Number
    On Error GoTo 0
    Probe = "8|" & r1 & "|" & UBound(a, 3) & ":" & a(-2, 1, 5) & "|E" & eBad
End Function
