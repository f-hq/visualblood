Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Error(11) & "|" & Error$(11) & "|" & Error(6)
End Function
