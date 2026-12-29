Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = CInt(0.5) & "," & CInt(1.5) & "," & CInt(2.5) & "," & CInt(-0.5) & "," & CInt(-1.5) & "," & CInt(-2.5)
    s = s & "|" & CLng(2.5) & "," & CLng(3.5) & "," & CLng(-2.5) & "," & CLng(-3.5)
    s = s & "|" & CByte(0.5) & "," & CByte(1.5) & "," & CByte(2.5)
    s = s & "|" & CInt("1.5") & "," & CInt(True) & "," & CInt(False)
    Probe = "8|" & s
End Function
