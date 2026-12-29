Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(-2 To -1, 1 To 2)
    a(-2, 1) = 10: a(-2, 2) = 20: a(-1, 1) = 30: a(-1, 2) = 40
    ReDim Preserve a(-2 To -1, 1 To 3)
    a(-1, 3) = 99
    Dim s1 As String
    s1 = a(-2, 1) & "," & a(-2, 2) & "," & a(-2, 3) & "," & a(-1, 1) & "," & a(-1, 2) & "," & a(-1, 3)
    ReDim Preserve a(-2 To -1, 1 To 1)
    Dim s2 As String
    s2 = UBound(a, 2) & ":" & a(-2, 1) & "," & a(-1, 1)
    Dim e1 As Long
    On Error Resume Next
    ReDim Preserve a(-3 To -1, 1 To 1)
    e1 = Err.Number
    Err.Clear
    On Error GoTo 0
    Probe = "8|" & s1 & "|" & s2 & "|e=" & e1
End Function
