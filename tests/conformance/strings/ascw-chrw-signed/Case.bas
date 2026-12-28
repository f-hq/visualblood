Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    Dim c1 As String, c2 As String, c3 As String
    c1 = ChrW(8364)
    c2 = ChrW(&H9000&)
    c3 = ChrW(-1)
    s = VarType(AscW(c1)) & ":" & AscW(c1)
    s = s & "|" & VarType(AscW(c2)) & ":" & AscW(c2)
    s = s & "|" & VarType(AscW(c3)) & ":" & AscW(c3)
    s = s & "|" & Len(c2) & "|" & Len(c3)
    On Error Resume Next
    Dim bad As String
    bad = ChrW(65536)
    s = s & "|E" & Err.Number: Err.Clear
    bad = ChrW(-32769)
    s = s & "|E" & Err.Number: Err.Clear
    Probe = s
End Function
