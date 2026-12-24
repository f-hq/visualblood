Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    Dim w As Variant
    Dim k As Variant
    Dim a() As Long
    v = Array(3, 1, 2)
    On Error Resume Next
    For Each k In v
        k = k + 1
        s = s & k
    Next k
    s = s & v(0) & " "
    For Each k In v
        v(2) = 8
        s = s & k & Failure()
    Next k
    For Each k In v
        v = 5: s = s & Failure()
        ReDim v(5): s = s & Failure()
        Erase v: s = s & Failure()
        w = v
        w = 5: s = s & Failure() & w & " "
        Exit For
    Next k
    s = s & UBound(v) & Failure()
    v = Array(1, 2)
    For Each k In v
    Next k
    v = 6
    s = s & v & Failure()
    ReDim a(2)
    For Each k In a
        ReDim a(5): s = s & Failure()
    Next k
    s = s & UBound(a)
    Probe = CStr(VarType(s)) & "|" & s
End Function
