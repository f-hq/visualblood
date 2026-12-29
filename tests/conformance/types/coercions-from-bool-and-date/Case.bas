Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dt As Date: dt = DateSerial(1900, 1, 1)
    Dim a As String, b As String
    a = CInt(True) & "|" & CLng(True) & "|" & CDbl(True) & "|" & CCur(True) & "|" & CDec(True) & "|" & CByte(False)
    b = CInt(dt) & "|" & CLng(dt) & "|" & CDbl(dt) & "|" & CCur(dt) & "|" & CDec(dt) & "|" & CBool(dt) & "|" & CBool(DateSerial(1899, 12, 30))
    Probe = "8|" & a & "||" & b
End Function
