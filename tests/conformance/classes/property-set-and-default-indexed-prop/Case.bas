Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim box As New IdxBox570
    box(1) = "alpha"
    box(2) = "beta"
    Dim other As New IdxBox570
    other(1) = "child"
    Set box.Target = other
    Probe = "8|" & box(1) & "|" & box(2) & "|" & box.Target(1)
End Function
