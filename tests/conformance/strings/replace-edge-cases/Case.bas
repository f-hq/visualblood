Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r1 As String, r2 As String, r3 As String, r4 As String, r5 As String, r6 As String
    r1 = Replace("abcdef", "c", "X", 3)
    r2 = Replace("abcdef", "a", "X", 3)
    r3 = Replace("aaabaa", "a", "Z", 2, 2)
    r4 = Replace("AbAbAb", "ab", "Q", 1, 2, vbTextCompare)
    r5 = Replace("abc", "x", "Y", 10)
    r6 = Replace("abc", "", "Y", 2)
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4 & "|[" & r5 & "]|" & r6
End Function
