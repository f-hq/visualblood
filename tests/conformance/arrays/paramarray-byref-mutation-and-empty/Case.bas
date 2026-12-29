Attribute VB_Name = "Case"
Option Explicit

Private Function CountArgs(ParamArray xs() As Variant) As String
    CountArgs = LBound(xs) & ".." & UBound(xs)
End Function

Private Sub BumpAll(ParamArray xs() As Variant)
    Dim i As Long
    For i = LBound(xs) To UBound(xs)
        xs(i) = xs(i) + 10
    Next i
End Sub

Public Function Probe() As String
    Dim a As Long: a = 1
    Dim b As Long: b = 2
    BumpAll a, b + 5, b
    Probe = "8|empty=" & CountArgs() & "|three=" & CountArgs(1, 2, 3) & "|mut=" & a & "," & b
End Function
