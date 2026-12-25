Attribute VB_Name = "Case"
Option Explicit

Private Type Pair
    A As Long
    B As Long
End Type

Private Sub TouchByRef(ByRef p As Pair)
    p.B = 77
End Sub

Public Function Probe() As String
    Dim p As Pair
    p.A = 10
    p.B = 20
    TouchByRef p
    Probe = "8|" & p.A & "," & p.B
End Function
