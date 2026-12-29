Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(1 To 2, 1 To 3)
    a(2, 3) = 99
    ReDim Preserve a(1 To 2, 1 To 4)
    Dim kept As Long: kept = a(2, 3)
    Dim e1 As Long, e2 As Long, e3 As Long, e4 As Long, tmp As Long
    On Error Resume Next
    Err.Clear
    ReDim Preserve a(1 To 3, 1 To 4)
    e1 = Err.Number
    Err.Clear
    ReDim Preserve a(1 To 2)
    e2 = Err.Number
    Erase a
    Err.Clear
    tmp = UBound(a)
    e3 = Err.Number
    Dim lo As Long: lo = 5
    Dim hi As Long: hi = 2
    Err.Clear
    ReDim a(lo To hi)
    e4 = Err.Number
    Probe = "8|" & kept & "|" & e1 & "," & e2 & "," & e3 & "," & e4
End Function
