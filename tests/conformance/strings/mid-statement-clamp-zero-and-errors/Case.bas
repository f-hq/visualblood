Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String, out As String
    s = "abcde": Mid(s, 2) = "XYZ": out = s
    s = "abcde": Mid(s, 2, 0) = "XYZ": out = out & "|" & s
    s = "abcde": Mid(s, 2, 3) = "W": out = out & "|" & s
    s = "abcde": Mid(s, 4, 10) = "12345": out = out & "|" & s
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: s = "abc": Mid(s, 10) = "X": e1 = Err.Number
    Err.Clear: s = "abc": Mid(s, 0) = "X": e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & out & "|E" & e1 & "|E" & e2
End Function
