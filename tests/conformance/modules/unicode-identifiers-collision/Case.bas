Attribute VB_Name = "Case"
Option Explicit

Private Function café() As Long
    café = 11
End Function

Private Function cafè() As Long
    cafè = 22
End Function

Public Function Probe() As String
    Dim naïve As Long
    naïve = 9
    Probe = "8|" & café() & "," & cafè() & "," & (café() + cafè() + naïve)
End Function
