Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(-2 To -1, 1 To 2)
    a(-2, 1) = 10: a(-2, 2) = 20: a(-1, 1) = 30: a(-1, 2) = 40
    ReDim Preserve a(-2 To -1, 1 To 3)
    a(-1, 3) = 99
    Dim s1 As String
    s1 = LBound(a, 1) & ":" & UBound(a, 1) & "," & LBound(a, 2) & ":" & UBound(a, 2) & "=" & a(-2, 1) & "," & a(-1, 2) & "," & a(-2, 3) & "," & a(-1, 3)
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: ReDim Preserve a(-1 To 0, 1 To 3): e1 = Err.Number
    Err.Clear: ReDim Preserve a(-2 To -1, 2 To 3): e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & s1 & "|E" & e1 & ",E" & e2
End Function
