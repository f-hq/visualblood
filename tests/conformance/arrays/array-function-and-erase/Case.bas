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
    Dim v As Variant
    Dim w() As Variant
    Dim f(1 To 2) As Long
    Dim d() As Long
    Dim c As Collection
    Dim n As Long
    Set c = New Collection
    c.Add Array(7, 8)
    v = Array(1, "a", 2.5, Empty, Null, True, c)
    For n = LBound(v) To UBound(v) - 1
        s = s & Show(v(n))
    Next n
    s = s & v(6).Count & c(1)(1) & c(1)(0) & " "
    s = s & LBound(Array()) & UBound(Array()) & Array(4, 5, 6)(2) & TypeName(Array(1)) & " "
    w = Array(1, 2)
    s = s & UBound(w) & w(1) & " "
    f(1) = 4
    Erase f
    v = Array(1, 2)
    Erase v
    s = s & f(1) & UBound(f) & Show(v)
    ReDim d(3)
    Erase d
    On Error Resume Next
    n = UBound(d): s = s & Failure()
    n = UBound(v): s = s & Failure()
    ReDim d(1): d(1) = 3
    s = s & d(1) & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
