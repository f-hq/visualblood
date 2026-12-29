Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = StrComp("a", "A", vbBinaryCompare) & "," & StrComp("a", "A", vbTextCompare) & "," & IsNull(StrComp(Null, "a"))
    Dim s2 As String: s2 = Asc("ABC") & "," & AscW(ChrW(&H20AC)) & "," & AscW(ChrW(-1)) & "," & Len(Chr(0)) & "," & Asc(Chr(0))
    Dim eEmpty As Long, tmp As Integer
    On Error Resume Next
    Err.Clear: tmp = Asc(""): eEmpty = Err.Number
    On Error GoTo 0
    Probe = "8|" & s1 & "|" & s2 & "|e=" & eEmpty
End Function
