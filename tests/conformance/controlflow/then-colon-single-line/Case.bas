Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim x As Long
    If 1 = 2 Then:
        x = 99
    Probe = "8|" & CStr(x)
End Function
