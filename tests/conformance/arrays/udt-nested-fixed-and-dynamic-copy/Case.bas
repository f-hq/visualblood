Attribute VB_Name = "Case"
Option Explicit

Private Type Inner460
    Tag As String * 3
    Nums(1 To 2) As Long
End Type

Private Type Outer460
    Inr As Inner460
    Dyn() As Long
End Type

Public Function Probe() As String
    Dim a As Outer460, b As Outer460
    a.Inr.Tag = "XY"
    a.Inr.Nums(1) = 11: a.Inr.Nums(2) = 22
    ReDim a.Dyn(1 To 2)
    a.Dyn(1) = 100: a.Dyn(2) = 200
    b = a
    b.Inr.Tag = "ZZZ"
    b.Inr.Nums(1) = 99
    b.Dyn(1) = 555
    Probe = "8|a=" & a.Inr.Tag & "," & a.Inr.Nums(1) & "," & a.Dyn(1) & "|b=" & b.Inr.Tag & "," & b.Inr.Nums(1) & "," & b.Dyn(1)
End Function
