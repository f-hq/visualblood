Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Long: a = InStr(1, "AbAbA", "ab", vbTextCompare)
    Dim b As Long: b = InStr(3, "AbAbA", "ab", vbTextCompare)
    Dim c As Long: c = InStr(10, "abc", "a")
    Dim d As Long: d = InStr(1, "", "a")
    Dim e As Long: e = InStrRev("AbAbA", "ab", -1, vbTextCompare)
    Dim f As Long: f = InStrRev("AbAbA", "ab", 3, vbTextCompare)
    Dim g As Long: g = InStrRev("abc", "a", 10)
    Probe = "8|" & a & "," & b & "," & c & "," & d & "|" & e & "," & f & "," & g
End Function
