Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(1 To 2, 1 To 3)
    a(1, 1) = 11: a(1, 2) = 12: a(1, 3) = 13
    a(2, 1) = 21: a(2, 2) = 22: a(2, 3) = 23
    ReDim Preserve a(1 To 2, 1 To 4)
    a(2, 4) = 24
    Dim s1 As String: s1 = a(1, 1) & "," & a(2, 3) & "," & a(1, 4) & "," & a(2, 4)
    ReDim Preserve a(1 To 2, 1 To 2)
    Dim s2 As String: s2 = UBound(a, 2) & ":" & a(1, 2) & "," & a(2, 2)
    On Error Resume Next
    ReDim Preserve a(1 To 3, 1 To 2)
    Dim e1 As Long: e1 = Err.Number: Err.Clear
    ReDim Preserve a(1 To 2, 0 To 2)
    Dim e2 As Long: e2 = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & s1 & "|" & s2 & "|e=" & e1 & "," & e2
End Function
