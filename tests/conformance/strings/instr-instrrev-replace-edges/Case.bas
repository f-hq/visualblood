Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String
    s1 = InStr(1, "abc", "") & "," & InStr(5, "abc", "a") & "," & InStr(2, "ababa", "ba")
    Dim s2 As String
    s2 = InStrRev("ababa", "aba") & "," & InStrRev("ababa", "aba", 4) & "," & InStrRev("abc", "") & "," & InStrRev("abc", "z")
    Dim s3 As String
    s3 = Replace("aaaa", "aa", "b") & "|" & Replace("aAaA", "a", "x", 2, 2, vbTextCompare) & "|" & Replace("abc", "z", "x")
    Probe = "8|" & s1 & "|" & s2 & "|" & s3
End Function
