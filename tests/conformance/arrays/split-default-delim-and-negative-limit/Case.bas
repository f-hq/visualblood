Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As String: a = Split("a  b c")
    Dim b() As String: b = Split("a,b,c", ",", -1)
    Dim c() As String: c = Split("a,b,c", ",", 1)
    Dim d() As String: d = Split("a,b,c", "x")
    Probe = "8|" & UBound(a) & ":" & Join(a, "|") & "|" & UBound(b) & ":" & Join(b, ";") & "|" & UBound(c) & ":" & c(0) & "|" & UBound(d) & ":" & d(0)
End Function
