Attribute VB_Name = "Case"
Option Private Module
Option Explicit

Public Function Helper(ByVal x As Long) As Long
    Helper = x * 3 + 1
End Function

Public Function Probe() As String
    Probe = "8|" & Helper(10)
End Function
