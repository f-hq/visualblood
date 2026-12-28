Attribute VB_Name = "Case"
Option Explicit

Private calls As Long

Private Function NextIdx() As Long
    calls = calls + 1
    NextIdx = 1
End Function

Public Function Probe() As String
    calls = 0
    Dim a(1 To 2) As String
    a(1) = "abcd"
    LSet a(NextIdx()) = "XY"
    Dim s1 As String
    s1 = CStr(calls) & ":" & a(1)
    RSet a(NextIdx()) = "Z"
    Dim s2 As String
    s2 = CStr(calls) & ":" & a(1)
    Mid(a(NextIdx()), 2, 2) = "PQ"
    Dim s3 As String
    s3 = CStr(calls) & ":" & a(1)
    Probe = "8|" & s1 & "|" & s2 & "|" & s3
End Function
