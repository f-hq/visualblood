Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = "[" & Replace("abcdef", "d", "X", 3) & "]|[" & Replace("abcdef", "d", "X", 10) & "]|[" & Replace("aaaa", "a", "b", 1, 2) & "]|[" & Replace("aaaa", "a", "b", 1, 0) & "]"
    b = "[" & Replace("aAbBa", "a", "Z", 2, -1, vbTextCompare) & "]|[" & Replace("abc", "", "X") & "]|[" & Replace("", "a", "X") & "]"
    Probe = "8|" & a & "||" & b
End Function
