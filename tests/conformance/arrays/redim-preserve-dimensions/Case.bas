Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    If IsArray(v) Then
        Show = CStr(VarType(v)) & "[] "
    ElseIf IsNull(v) Then
        Show = "null "
    Else
        Show = CStr(VarType(v)) & ":" & CStr(v) & " "
    End If
End Function

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim a() As Long
    Dim v As Variant
    Dim i As Long
    Dim j As Long
    ReDim a(1, 2)
    For i = 0 To 1
        For j = 0 To 2
            a(i, j) = i * 10 + j + 1
        Next j
    Next i
    ReDim Preserve a(1, 3)
    s = UBound(a, 2) & "," & a(1, 2) & "," & a(1, 3) & " "
    ReDim Preserve a(1, 1)
    s = s & UBound(a, 2) & "," & a(1, 1) & " "
    On Error Resume Next
    ReDim Preserve a(2, 1): s = s & Failure()
    ReDim Preserve a(1, 1 To 2): s = s & Failure()
    ReDim Preserve a(5): s = s & Failure()
    ReDim a(3, 1 To 0): s = s & Failure()
    s = s & UBound(a, 1): s = s & Failure()
    ReDim a(2): a(1) = 5
    i = -3
    ReDim Preserve a(i): s = s & Failure() & UBound(a) & a(1) & " "
    ReDim v(i): s = s & Failure() & TypeName(v) & " "
    ReDim a(-5 To -3, 2)
    s = s & LBound(a) & UBound(a, 2) & a(-4, 1) & " "
    ReDim v(1 To 2, 1 To 2)
    v(2, 1) = "k"
    ReDim Preserve v(1 To 2, 1 To 3)
    s = s & Show(v) & Show(v(2, 1)) & Show(v(2, 3)) & UBound(v, 2)
    Probe = CStr(VarType(s)) & "|" & s
End Function
