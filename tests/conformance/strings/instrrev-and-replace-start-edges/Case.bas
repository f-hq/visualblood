Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim r1 As Long, r2 As Long, r3 As Long, r4 As Long
    r1 = InStrRev("abABab", "ab", -1, vbBinaryCompare)
    r2 = InStrRev("abABab", "ab", 4, vbTextCompare)
    r3 = InStrRev("abc", "a", 10)
    r4 = InStrRev("abc", "", 2)
    Dim s1 As String, s2 As String, s3 As String
    s1 = Replace("xx-aa-aa-aa", "aa", "B", 4, 2)
    s2 = Replace("aa-aa", "aa", "B", 1, 0)
    s3 = Replace("Aa-aA", "aa", "Z", 1, -1, vbTextCompare)
    Probe = "8|" & CStr(r1) & "," & CStr(r2) & "," & CStr(r3) & "," & CStr(r4) & "|" & s1 & "|" & s2 & "|" & s3
End Function
