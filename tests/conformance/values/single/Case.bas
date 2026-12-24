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
    Dim f As Single
    Dim d As Double
    Dim v As Variant
    f = 0.1
    d = f
    v = f
    s = f & " " & d & " " & VarType(v) & TypeName(f) & " " & CStr(f = 0.1) & " " & f * 3 & " " & 1.5! & " "
    s = s & VarType(f * 3) & VarType(f * 3#) & VarType(f + CLng(1)) & VarType(f + "1") & VarType(-f) & VarType(Abs(f)) & VarType(f ^ 2) & VarType(f / 3) & VarType(Int(f)) & VarType(Fix(f)) & VarType(Sqr(f)) & VarType(Sgn(f)) & " "
    s = s & CSng(1 / 3) & " " & CSng(123456789) & " " & CSng(0.00001) & " " & CSng(16777216) & " " & CSng(0.519061148) & " " & CSng(3.4028235E+38) & " " & CSng("2.5") & " " & Str(CSng(0.5)) & " "
    s = s & (CSng(0.1) + CSng(0.2)) & " " & (CSng(0.1) + 0.2) & " " & CInt(CSng(2.5)) & " " & (1.7332530178673948) & " "
    On Error Resume Next
    f = 1E+39: s = s & Failure()
    v = CSng("x"): s = s & Failure()
    v = CSng(Null): s = s & Failure()
    f = 1E+38: f = f * 10: s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
