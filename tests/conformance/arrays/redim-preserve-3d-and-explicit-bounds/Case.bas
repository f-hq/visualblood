Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(1 To 2, 10 To 11, 0 To 1)
    a(1, 10, 0) = 11: a(2, 11, 1) = 22
    ReDim Preserve a(1 To 2, 10 To 11, 0 To 3)
    a(2, 11, 3) = 99
    ReDim Preserve a(1 To 2, 10 To 11, 0 To 2)
    Probe = "8|" & LBound(a, 1) & ".." & UBound(a, 1) & "," & LBound(a, 2) & ".." & UBound(a, 2) & "," & LBound(a, 3) & ".." & UBound(a, 3) & "|" & a(1, 10, 0) & "," & a(2, 11, 1) & "," & a(2, 11, 2)
End Function
