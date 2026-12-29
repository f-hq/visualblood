Attribute VB_Name = "Case"
Option Explicit

Private Function Fmt(ByVal v As Variant) As String
    If IsNull(v) Then Fmt = "NULL" Else Fmt = CStr(v)
End Function

Private Function TryRev(ByVal s1 As Variant, ByVal s2 As Variant) As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant: r = InStrRev(s1, s2)
    If Err.Number <> 0 Then TryRev = "E" & Err.Number Else TryRev = Fmt(r)
End Function

Public Function Probe() As String
    Dim a As String, b As String
    a = InStr(1, "abc", "") & "|" & InStr(2, "abc", "") & "|" & InStr(5, "abc", "") & "|" & InStr(1, "", "") & "|" & Fmt(InStr(Null, "a")) & "|" & Fmt(InStr("a", Null))
    b = InStrRev("abc", "") & "|" & InStrRev("abc", "", 2) & "|" & InStrRev("abc", "", 5) & "|" & InStrRev("", "") & "|" & TryRev(Null, "a") & "|" & TryRev("a", Null)
    Probe = "8|" & a & "||" & b
End Function
