Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim impl As New GreeterB7
    Dim g As IGreeterB7
    Set g = impl
    g.Prefix = "Hi "
    g.Bump 3
    g.Bump 4
    Probe = "8|" & g.Greet("VB") & "," & g.Count & "," & (TypeOf impl Is IGreeterB7) & "," & (TypeOf g Is GreeterB7)
End Function
