Attribute VB_Name = "Case"
Option Explicit

Private Function SumAll(ParamArray xs() As Variant) As String
    Dim i As Long
    Dim total As Long
    If UBound(xs) < LBound(xs) Then
        SumAll = "empty:" & LBound(xs) & ":" & UBound(xs) & ":" & IsMissing(xs)
        Exit Function
    End If
    For i = LBound(xs) To UBound(xs)
        total = total + CLng(xs(i))
    Next i
    SumAll = CStr(total) & ":" & LBound(xs) & ":" & UBound(xs) & ":" & IsMissing(xs)
End Function

Private Function PrefixJoin(ByVal sep As String, ParamArray parts() As Variant) As String
    Dim i As Long
    Dim r As String
    For i = LBound(parts) To UBound(parts)
        If i > LBound(parts) Then r = r & sep
        r = r & CStr(parts(i))
    Next i
    PrefixJoin = r
End Function

Public Function Probe() As String
    Probe = "8|" & SumAll() & "|" & SumAll(10, 20, 30) & "|" & PrefixJoin("-", "a", "b", "c") & "|" & PrefixJoin("-")
End Function
