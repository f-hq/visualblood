Attribute VB_Name = "Case"
Option Explicit
Option Base 1

Private Function PaBound(ParamArray xs() As Variant) As String
    PaBound = LBound(xs) & ".." & UBound(xs)
End Function

Public Function Probe() As String
    Dim a As Variant: a = Array(10, 20, 30)
    Dim b As Variant: b = VBA.Array(10, 20, 30)
    Dim c As Variant: c = Split("x,y", ",")
    Dim d(3) As Long
    Probe = "8|" & LBound(a) & ".." & UBound(a) & "|" & LBound(b) & ".." & UBound(b) & "|" & LBound(c) & ".." & UBound(c) & "|" & LBound(d) & ".." & UBound(d) & "|" & PaBound(1, 2)
End Function
