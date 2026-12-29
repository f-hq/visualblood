Attribute VB_Name = "Case"
Option Explicit

Private Type Pack590
    nums(1 To 2) As Long
    dyn() As String
    bag As Collection
End Type

Public Function Probe() As String
    Dim p1 As Pack590, p2 As Pack590
    p1.nums(1) = 10: p1.nums(2) = 20
    ReDim p1.dyn(0 To 1)
    p1.dyn(0) = "a": p1.dyn(1) = "b"
    Set p1.bag = New Collection
    p1.bag.Add "orig"
    p2 = p1
    p2.nums(1) = 99
    p2.dyn(0) = "Z"
    p2.bag.Add "shared"
    Probe = "8|" & p1.nums(1) & ":" & p2.nums(1) & "|" & p1.dyn(0) & ":" & p2.dyn(0) & "|" & p1.bag.Count & ":" & p2.bag.Count
End Function
