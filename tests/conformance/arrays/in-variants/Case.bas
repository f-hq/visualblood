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

Private Sub Mark(v As Variant)
    v(1) = 99
End Sub

Private Function Marked(ByVal v As Variant) As String
    v(1) = 55
    Marked = v(1) & " "
End Function

Private Function Made() As Long()
    Dim a(2) As Long
    a(1) = 4
    Made = a
End Function

Public Function Probe() As String
    Dim s As String
    Dim a(1 To 3) As Long
    Dim b() As Long
    Dim t() As String
    Dim v As Variant
    Dim w As Variant
    Dim n As Long
    a(1) = 1
    v = a
    v(1) = 5
    s = a(1) & v(1) & TypeName(v) & VarType(v) & TypeName(a) & IsArray(a) & " "
    s = s & Marked(a) & a(1) & " "
    Mark a
    s = s & a(1) & " "
    b = v
    b(1) = 6
    s = s & v(1) & b(1) & LBound(b) & " "
    b = Made()
    s = s & b(1) & Made()(1) & UBound(Made()) & " "
    w = Array(1, Array("p", "q"), 2.5)
    w(1)(0) = "z"
    v = w(1)
    v(1) = "own"
    s = s & w(1)(0) & w(1)(1) & v(1) & Show(w) & Show(w(2)) & " "
    On Error Resume Next
    n = v + 1: s = s & Failure()
    n = Len(v): s = s & Failure()
    s = s & CStr(v): s = s & Failure()
    v = 5
    n = v(0): s = s & Failure()
    n = UBound(v): s = s & Failure()
    v = Empty
    n = UBound(v): s = s & Failure()
    t = Array("a"): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
