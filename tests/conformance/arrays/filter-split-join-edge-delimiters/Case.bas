Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s0() As String, s1() As String, s2() As String, s3() As String
    s0 = Split("", ",")
    s1 = Split("a,,b", ",")
    s2 = Split("a,b,c,d", ",", 2)
    s3 = Split("abc", "")
    Dim src(0 To 3) As String
    src(0) = "Apple": src(1) = "banana": src(2) = "APRICOT": src(3) = "cherry"
    Dim f1() As String, f2() As String
    f1 = Filter(src, "ap", True, vbTextCompare)
    f2 = Filter(src, "ap", False, vbTextCompare)
    Probe = "8|" & UBound(s0) & "|" & Join(s1, "|") & "|" & UBound(s2) & ":" & s2(1) & "|" & UBound(s3) & ":" & s3(0) & "|" & Join(f1, ",") & "/" & Join(f2, ",") & "|" & Join(s0, "-")
End Function
