Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim g As New IdxGrid480
    g.Item(1) = "one"
    g(2) = "two"
    g(3) = g(1) & "+" & g.Item(2)
    Probe = "8|" & g(1) & "|" & g.Item(2) & "|" & g(3)
End Function
