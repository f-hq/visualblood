Attribute VB_Name = "Case"
Option Explicit

Private Function TryDec(ByVal v As Variant) As String
    On Error Resume Next
    Err.Clear
    Dim d As Variant
    d = CDec(v)
    If Err.Number <> 0 Then
        TryDec = "E" & Err.Number
    Else
        TryDec = VarType(d) & ":" & CStr(d)
    End If
End Function

Public Function Probe() As String
    Dim a As String, b As String
    a = TryDec("$123.45") & "|" & TryDec("(5.25)") & "|" & TryDec("1,234.50") & "|" & TryDec("12-") & "|" & TryDec("12+")
    b = TryDec("1d2") & "|" & TryDec("&HFF") & "|" & TryDec(Empty) & "|" & TryDec(True) & "|" & TryDec(False) & "|" & TryDec("0.123456789012345678901234567899")
    Probe = "8|" & a & "||" & b
End Function
