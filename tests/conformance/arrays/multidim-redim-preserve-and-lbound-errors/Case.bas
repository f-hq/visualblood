Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As Long
    ReDim a(1 To 2, 0 To 1, 5 To 6)
    a(1, 0, 5) = 105: a(2, 1, 6) = 216
    ReDim Preserve a(1 To 2, 0 To 1, 5 To 8)
    Dim grew As String: grew = UBound(a, 3) & ":" & a(1, 0, 5) & "," & a(2, 1, 6) & "," & a(2, 1, 8)
    ReDim Preserve a(1 To 2, 0 To 1, 5 To 5)
    Dim shrunk As String: shrunk = UBound(a, 3) & ":" & a(1, 0, 5)
    Dim eNonLast As Long, eLower As Long
    On Error Resume Next
    Err.Clear: ReDim Preserve a(1 To 3, 0 To 1, 5 To 5): eNonLast = Err.Number
    Err.Clear: ReDim Preserve a(1 To 2, 0 To 1, 4 To 5): eLower = Err.Number
    On Error GoTo 0
    Probe = "8|" & grew & "|" & shrunk & "|e=" & eNonLast & "," & eLower
End Function
