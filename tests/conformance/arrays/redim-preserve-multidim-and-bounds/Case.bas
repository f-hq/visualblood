Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(1 To 2, -1 To 1)
    a(1, -1) = 11: a(1, 0) = 12: a(1, 1) = 13
    a(2, -1) = 21: a(2, 0) = 22: a(2, 1) = 23
    ReDim Preserve a(1 To 2, -1 To 2)
    a(1, 2) = 14: a(2, 2) = 24
    Dim s1 As String
    s1 = a(1, -1) & "," & a(1, 1) & "," & a(1, 2) & "," & a(2, -1) & "," & a(2, 2)

    ReDim Preserve a(1 To 2, -1 To 0)
    Dim s2 As String
    s2 = LBound(a, 2) & ".." & UBound(a, 2) & ":" & a(1, -1) & "," & a(1, 0) & "," & a(2, -1) & "," & a(2, 0)

    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: ReDim Preserve a(1 To 3, -1 To 0): e1 = Err.Number
    Err.Clear: ReDim Preserve a(1 To 2, 0 To 1): e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & s1 & "|" & s2 & "|e=" & CStr(e1) & "," & CStr(e2)
End Function
