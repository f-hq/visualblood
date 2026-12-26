Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Format(123456789012#, "0.0000000000") & "," & Format(1.5, "0." & String(19, "0"))
End Function
