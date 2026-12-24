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
    Dim t() As String
    Dim n(1) As Long
    Dim m(1, 1) As String
    v = Split("a,b,,c", ",")
    s = UBound(v) & Join(v, "|") & " " & Show(v) & UBound(Split("a b  c")) & LBound(Split("")) & UBound(Split("")) & " "
    s = s & UBound(Split("abc", "")) & Split("a,b,c", ",", 2)(1) & UBound(Split("a,b", ",", 0)) & Split("a,b", ",", 1)(0) & UBound(Split("a,b,c", ",", -1)) & " "
    s = s & UBound(Split("aXbxc", "x", -1, vbTextCompare)) & UBound(Split("aXbxc", "x")) & UBound(Split("aXbxc", "x", , 1)) & UBound(Split("a--b--", "--")) & " "
    t = Split("p q")
    s = s & t(1) & Join(t) & Join(t, "") & " "
    s = s & Join(Array("a", 1, 2.5, True, Empty, "z"), "-") & "[" & Join(Array()) & "] " & Join(Split("1,2,3", ","), "+") & " "
    On Error Resume Next
    v = Split("a", ",", -2): s = s & Failure()
    v = Split(Null): s = s & Failure()
    v = Join(n): s = s & Failure()
    v = Join(m): s = s & Failure()
    v = Join(Array(1, Null)): s = s & Failure()
    v = Join(Array(1, Array(2))): s = s & Failure()
    v = Join(5): s = s & Failure()
    v = Join(Array(CVErr(5))): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
