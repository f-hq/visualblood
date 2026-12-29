Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(5 To 5): a(5) = 77
    ReDim Preserve a(5 To 8): a(8) = 99
    Dim mid As String: mid = LBound(a) & ".." & UBound(a) & ":" & a(5) & "," & a(6) & "," & a(8)
    ReDim Preserve a(5 To 5)
    Dim b() As Long
    ReDim b(-5 To -2): b(-5) = 1: b(-2) = 4
    ReDim Preserve b(-5 To -1): b(-1) = 9
    Probe = "8|" & mid & "|" & LBound(a) & ".." & UBound(a) & ":" & a(5) & "|" & LBound(b) & ".." & UBound(b) & ":" & b(-5) & "," & b(-2) & "," & b(-1)
End Function
