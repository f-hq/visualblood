Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim f(1 To 2, 0 To 1, -1 To 0) As Long
    f(1, 0, -1) = 11: f(2, 1, 0) = 22
    Dim beforeErase As String: beforeErase = CStr(f(1, 0, -1)) & "," & CStr(f(2, 1, 0))
    Erase f
    Dim afterErase As String: afterErase = CStr(LBound(f, 3)) & ":" & CStr(UBound(f, 3)) & "=" & CStr(f(2, 1, 0))

    Dim d() As Long
    ReDim d(1 To 2, 1 To 2, 1 To 2)
    d(1, 2, 1) = 77: d(2, 1, 2) = 88
    ReDim Preserve d(1 To 2, 1 To 2, 1 To 3)
    d(2, 2, 3) = 99
    Dim grown As String: grown = CStr(d(1, 2, 1)) & "," & CStr(d(2, 1, 2)) & "," & CStr(d(2, 2, 3))
    ReDim Preserve d(1 To 2, 1 To 2, 1 To 1)
    Probe = "8|" & beforeErase & "|" & afterErase & "|" & grown & "|" & CStr(UBound(d, 3)) & ":" & CStr(d(1, 2, 1))
End Function
