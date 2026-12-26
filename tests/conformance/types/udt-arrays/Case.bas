Attribute VB_Name = "Case"
Option Explicit

Private Type Item
    n As Long
    tag As String
End Type

Private mItems(0 To 1) As Item

Public Function Probe() As String
    Dim q(1 To 3) As Item
    Dim d() As Item
    q(2).n = 7
    q(2).tag = "ok"
    mItems(1).n = 11
    ReDim d(1 To 2)
    d(1).n = 5
    d(2).n = 9
    Probe = "8|" & CStr(q(2).n) & "," & q(2).tag & "," & CStr(mItems(1).n) & "," & CStr(d(1).n) & "," & CStr(d(2).n)
End Function
