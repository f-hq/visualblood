Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim x As Long, r As Long
    x = 12
    ' This comment continues onto the next line _
    x = 999
    Rem Another continued comment _
    x = 888
    If x = 1 Then
        r = 1
    ElseIf x = 2 Then
        r = 2
    ElseIf x = 3 Then
        r = 3
    ElseIf x = 12 Then
        r = 12
    Else
        r = 0
    End If
    Probe = "8|" & x & "," & r
End Function
