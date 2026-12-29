Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New CBox560
    Dim i As IBox560
    Set i = c
    i.Val = 15
    Dim n As Long: n = 5
    i.Bump n
    Probe = "8|" & i.Val & "|" & c.Val & "|" & n
End Function
