Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s0() As String: s0 = Split("", ",")
    Dim s1() As String: s1 = Split("abc", "")
    Dim s2() As String: s2 = Split("a,b,c", ",", 0)
    Dim s3() As String: s3 = Split("a,b,c", ",", 1)
    Dim s4() As String: s4 = Split("a,b,c", ",", 2)
    Dim r1 As String: r1 = Replace("", "a", "b")
    Dim r2 As String: r2 = Replace("aaa", "", "x")
    Dim r3 As String: r3 = Replace("aaa", "a", "bb", 2, 1)
    Dim r4 As String: r4 = Replace("abc", "b", "X", 10)
    Probe = "8|" & LBound(s0) & ":" & UBound(s0) & "|" & LBound(s1) & ":" & UBound(s1) & ":" & s1(0) & "|" & UBound(s2) & "|" & UBound(s3) & ":" & s3(0) & "|" & UBound(s4) & ":" & s4(0) & "/" & s4(1) & "|[" & r1 & "]|[" & r2 & "]|[" & r3 & "]|[" & r4 & "]"
End Function
