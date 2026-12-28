Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = Replace("abcabcabc", "a", "X", 2, 1)
    Dim s2 As String: s2 = Replace("abcabcabc", "a", "X", 2)
    Dim s3 As String: s3 = Replace("abc", "a", "X", 10)
    Dim s4 As String: s4 = Replace("abc", "a", "X", 2, 0)
    Dim s5 As String: s5 = Replace("abc", "", "X", 2)
    Dim s6 As String: s6 = Replace("AbCaBc", "ab", "Z", 1, -1, vbTextCompare)
    Dim s7 As String: s7 = Replace("AbCaBc", "ab", "Z", 1, -1, vbBinaryCompare)
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5 & "|" & s6 & "|" & s7
End Function
