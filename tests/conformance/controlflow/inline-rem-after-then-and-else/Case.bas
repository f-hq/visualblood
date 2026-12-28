Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = ""
    If True Then: Rem comment after then colon
    s = s & "a"
    If False Then
        s = s & "bad"
    Else: Rem comment after else colon
        s = s & "b"
    End If
    If False Then s = s & "no" Else: Rem inline else rem
    s = s & "c"
    Probe = "8|" & s
End Function
