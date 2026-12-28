Attribute VB_Name = "PaBox"
Option Explicit
Public Val As Long

Public Function SumMut(ByVal tag As String, ParamArray xs() As Variant) As String
    Dim i As Long, s As Long
    If UBound(xs) >= LBound(xs) Then
        For i = LBound(xs) To UBound(xs)
            s = s + CLng(xs(i))
            xs(i) = CLng(xs(i)) * 10
        Next i
    End If
    SumMut = tag & ":" & s
End Function

Public Function CheckMeShadow() As String
    Dim Val As Long
    Val = 999
    Bump Me.Val
    CheckMeShadow = Val & "/" & Me.Val
End Function

Private Sub Bump(ParamArray p() As Variant)
    p(0) = p(0) + 1
End Sub
