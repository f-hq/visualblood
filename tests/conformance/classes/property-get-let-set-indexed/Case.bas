Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As New IdxBag440
    b.Slot(1) = 42
    Dim c As New Collection
    c.Add "ok"
    Set b.Slot(2) = c
    Dim o As Object: Set o = b.Slot(2)
    Probe = "8|" & b.Slot(1) & "|" & o(1) & "|" & b.Log
End Function
