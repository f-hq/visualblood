Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a(1 To 3) As Long
    Dim d() As String
    Dim x As Variant
    Dim s As String
    a(1) = 1: a(2) = 2: a(3) = 3
    For Each x In a
        s = s & CStr(x)
        a(3) = 9
        x = 7
    Next x
    s = s & TypeName(x) & CStr(a(1)) & CStr(a(3)) & " "
    ReDim d(0 To 1)
    d(0) = "p": d(1) = "q"
    On Error Resume Next
    For Each x In d
        ReDim d(0 To 5)
        s = s & x & CStr(Err.Number) & " "
        Err.Clear
    Next
    ReDim d(0 To 2)
    s = s & CStr(Err.Number) & CStr(UBound(d)) & " "
    d(1) = "r"
    For Each x In d
        If x = "r" Then Exit For
    Next x
    ReDim d(0 To 3)
    s = s & x & CStr(Err.Number) & CStr(UBound(d)) & " "
    For Each x In d
        GoTo Out
    Next x
Out:
    ReDim d(0 To 4)
    s = s & CStr(Err.Number) & CStr(UBound(d))
    Probe = CStr(VarType(s)) & "|" & s
End Function
