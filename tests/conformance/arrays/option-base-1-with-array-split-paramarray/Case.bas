Attribute VB_Name = "Case"
Option Explicit
Option Base 1

Private Function PaBounds(ParamArray xs() As Variant) As String
    PaBounds = LBound(xs) & ":" & UBound(xs)
End Function

Public Function Probe() As String
    Dim fixedArr(3) As Long
    Dim dynArr() As Long
    ReDim dynArr(2)
    Dim a As Variant: a = Array(10, 20, 30)
    Dim sp() As String: sp = Split("x,y", ",")
    Dim fl() As String: fl = Filter(Array("aa", "bb"), "a")
    Dim e As Variant: e = Array()
    Probe = "8|" & LBound(fixedArr) & ":" & UBound(fixedArr) & "|" & LBound(dynArr) & ":" & UBound(dynArr) & "|" & LBound(a) & ":" & UBound(a) & "|" & PaBounds(1, 2) & "|" & LBound(sp) & ":" & UBound(sp) & "|" & LBound(fl) & ":" & UBound(fl) & "|" & LBound(e) & ":" & UBound(e)
End Function
