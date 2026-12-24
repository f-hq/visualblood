Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    Show = CStr(VarType(v)) & ":" & CStr(v) & " "
End Function

Private Sub AddOne(n As LongPtr)
    n = n + 1
End Sub

Public Function Probe() As String
    Dim a As LongLong, p As LongPtr, n As Long, i As LongLong
    Dim items(1 To 2) As LongPtr
    Dim v As Variant
    Dim s As String
    s = Show(a) & TypeName(p) & " "
    a = 5
    n = 2147483647
    s = s & Show(a + n) & Show(a * 2) & Show(a / 2) & Show(a \ 2) & Show(a Mod 3) & Show(-a) & Show(Not a)
    s = s & Show(a And 4) & Show(a ^ 2) & Show(a + 1.5) & Show(a & "x") & Show(a > 4) & Show(Abs(-a)) & Show(Sgn(a))
    s = s & Show(CLngLng(2.5)) & Show(CLngPtr("7")) & Show(5^) & Show(&HFF^) & Show(9223372036854775807^)
    p = 41
    AddOne p
    items(1) = p
    s = s & CStr(items(1)) & CStr(items(2)) & CStr(CLng(p)) & " "
    For i = 1 To 3
        s = s & CStr(i)
    Next i
    v = CLngLng(5)
    s = s & " " & Show(v + n) & Show(v = 5) & Show(v \ 2)
    a = 9223372036854775807^
    On Error Resume Next
    a = a + 1
    s = s & CStr(Err.Number)
    Err.Clear
    a = CLngLng(1E+19)
    s = s & CStr(Err.Number)
    Err.Clear
    n = CLng(a)
    s = s & CStr(Err.Number) & " "
    v = a
    s = s & CStr(VarType(v + 1))
    Probe = CStr(VarType(s)) & "|" & s
End Function
