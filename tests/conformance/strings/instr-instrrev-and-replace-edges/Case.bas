Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Long: a = InStr(1, "ababa", "ba")
    Dim b As Long: b = InStr(3, "ababa", "ba")
    Dim c As Long: c = InStr(9, "ababa", "a")
    Dim d As Long: d = InStr(2, "ababa", "")
    Dim e As Long: e = InStr(1, "AbC", "bc", vbTextCompare)
    Dim f As Long: f = InStrRev("ababa", "ba")
    Dim g As Long: g = InStrRev("ababa", "ba", 4)
    Dim h As Long: h = InStrRev("ababa", "ba", 99)
    Dim r1 As String: r1 = Replace("a-b-a-b", "a", "X", 3, 1)
    Dim r2 As String: r2 = Replace("a-b-a-b", "a", "X", 1, 0)
    Dim r3 As String: r3 = Replace("AaBb", "a", "Z", 1, -1, vbTextCompare)
    Probe = "8|" & a & "," & b & "," & c & "," & d & "," & e & "|" & f & "," & g & "," & h & "|" & r1 & "|" & r2 & "|" & r3
End Function
