Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As New CIdxProp
    b.Cell = "one"
    b.Cell(2) = "two"
    b.Cell(idx:=3) = "three"
    Dim c As New Collection
    c.Add "hello"
    Set b.Slot(1) = c
    Probe = b.Cell & "," & b.Cell(2) & "," & b.Cell(3) & "|" & b.Slot(1)(1)
End Function
