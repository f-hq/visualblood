Attribute VB_Name = "Case"
Option Explicit

Private Type Bag
    n As Long
    fixArr(1 To 2) As Long
    dynArr() As Long
End Type

Public Function Probe() As String
    Dim a As Bag, b As Bag
    a.n = 10
    a.fixArr(1) = 1: a.fixArr(2) = 2
    ReDim a.dynArr(1 To 2)
    a.dynArr(1) = 100: a.dynArr(2) = 200
    b = a
    b.n = 99
    b.fixArr(1) = 88
    b.dynArr(1) = 777
    Probe = "8|a=" & a.n & "," & a.fixArr(1) & "," & a.dynArr(1) & "|b=" & b.n & "," & b.fixArr(1) & "," & b.dynArr(1)
End Function
