Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim got As String
10  On Error GoTo ErrHandler
20  GoTo SkipPart
30  got = "bad"
40 SkipPart:
50  got = "ok"
60  Err.Raise 11
70  Exit Function
80 ErrHandler:
90  Probe = "8|" & got & "|" & Erl & "|" & Err.Number
End Function
