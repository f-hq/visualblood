Attribute VB_Name = "Case"
Option Explicit

Private Function TryFmt(ByVal v As Variant, ByVal f As String) As String
    On Error Resume Next
    Err.Clear
    Dim r As String
    r = Format(v, f)
    If Err.Number <> 0 Then TryFmt = "E" & Err.Number Else TryFmt = "[" & r & "]"
End Function

Public Function Probe() As String
    Dim e As Variant, n As Variant
    n = Null
    Dim r1 As String, r2 As String, r3 As String, r4 As String
    r1 = TryFmt(e, "0.00") & "|" & TryFmt(n, "0.00") & "|" & TryFmt("hello", "0.00")
    r2 = TryFmt(e, "0;-0;zero;null") & "|" & TryFmt(n, "0;-0;zero;null") & "|" & TryFmt(0, "0;-0;zero;null") & "|" & TryFmt(-5, "0;-0;zero;null")
    r3 = TryFmt("abc", "0;-0;zero;null") & "|" & TryFmt(e, "General Date") & "|" & TryFmt(n, "General Date")
    r4 = TryFmt(e, "") & "|" & TryFmt(n, "")
    Probe = "8|" & r1 & "||" & r2 & "||" & r3 & "||" & r4
End Function
