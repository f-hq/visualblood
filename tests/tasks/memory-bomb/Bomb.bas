Attribute VB_Name = "Bomb"
Option Explicit

' Doubles a text and ignores the errors.
Sub Main()
    Dim s As String
    On Error Resume Next
    s = "blood "
    Do
        s = s & s
    Loop
End Sub
