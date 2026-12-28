Attribute VB_Name = "Case"
Option Explicit

Private Function TryLike(ByVal s As Variant, ByVal pat As Variant) As String
    On Error Resume Next
    Dim r As Variant
    r = (s Like pat)
    If Err.Number <> 0 Then
        TryLike = "E" & Err.Number
        Err.Clear
    ElseIf IsNull(r) Then
        TryLike = "Null"
    Else
        TryLike = CStr(r)
    End If
End Function

Public Function Probe() As String
    Dim s As String
    s = TryLike("a*b", "a[*]b") & "|" & TryLike("axb", "a[*]b")
    s = s & "|" & TryLike("a?b", "a[?]b") & "|" & TryLike("a#b", "a[#]b")
    s = s & "|" & TryLike("a[b", "a[[]b") & "|" & TryLike("a]b", "a]b")
    s = s & "|" & TryLike("-", "[-a]") & "|" & TryLike("a", "[a-]")
    s = s & "|" & TryLike("b", "[!-a]") & "|" & TryLike("-", "[!-a]")
    s = s & "|" & TryLike("ab", "a[]b") & "|" & TryLike("", "[]")
    s = s & "|" & TryLike("a", "[z-a]") & "|" & TryLike("a", "[abc")
    s = s & "|" & TryLike(Null, "*") & "|" & TryLike("a", Null)
    Probe = s
End Function
