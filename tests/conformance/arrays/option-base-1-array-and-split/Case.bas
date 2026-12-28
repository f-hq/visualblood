Attribute VB_Name = "Case"
Option Explicit
Option Base 1

Public Function Probe() As String
    Dim a(3) As Long
    Dim v1 As Variant: v1 = Array(10, 20)
    Dim v2 As Variant: v2 = VBA.Array(10, 20)
    Dim sp() As String: sp = Split("x,y", ",")
    Probe = "8|a=" & LBound(a) & ".." & UBound(a) & "|v1=" & LBound(v1) & ".." & UBound(v1) & ":" & v1(1) & _
        "|v2=" & LBound(v2) & ".." & UBound(v2) & ":" & v2(0) & "|sp=" & LBound(sp) & ".." & UBound(sp)
End Function
