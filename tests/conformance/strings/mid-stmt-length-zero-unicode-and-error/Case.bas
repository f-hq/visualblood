Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = "abcdef"
    Mid(s, 2, 3) = "Z"
    Dim r1 As String: r1 = s
    Mid(s, 2, 0) = "XXX"
    Dim r2 As String: r2 = s
    Mid(s, 2, 2) = ""
    Dim r3 As String: r3 = s
    Mid(s, 5, 10) = "12345"
    Dim r4 As String: r4 = s
    Dim u As String
    u = ChrW(&H3B1) & ChrW(&H3B2) & ChrW(&H3B3) & ChrW(&H3B4)
    Mid(u, 2, 2) = "XY"
    Dim r5 As String: r5 = AscW(Mid(u, 1, 1)) & "," & Mid(u, 2, 2) & "," & AscW(Mid(u, 4, 1))
    On Error Resume Next
    Err.Clear
    Mid(s, 10, 1) = "Q"
    Dim e1 As Long: e1 = Err.Number
    Err.Clear
    Mid(s, 0, 1) = "Q"
    Dim e2 As Long: e2 = Err.Number
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4 & "|" & r5 & "|" & e1 & "," & e2
End Function
