Attribute VB_Name = "Case"
Option Explicit

Private Type NumBox
    n As Long
End Type

Private Sub Bump(ByRef x As Long)
    x = x + 10
End Sub

Public Function Probe() As String
    Dim a As Long: a = 5
    Bump a
    Dim b As Long: b = 5
    Bump (b)
    Dim c As Long: c = 5
    Bump c + 0
    Dim arr(1 To 2) As Long
    arr(1) = 1: arr(2) = 2
    Bump arr(2)
    Dim u As NumBox
    u.n = 7
    Bump u.n
    Probe = "8|" & a & "," & b & "," & c & "|" & arr(1) & "," & arr(2) & "|" & u.n
End Function
