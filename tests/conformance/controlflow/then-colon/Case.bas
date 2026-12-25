Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim x As Long, y As Long, a As Long, b As Long
    If True Then: x = 1: y = 2
    If False Then: a = 1: b = 2
    Probe = "8|" & x & "," & y & "," & a & "," & b
End Function
