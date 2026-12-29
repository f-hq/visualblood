Attribute VB_Name = "Case"
Option Explicit

Private Function ArrDesc(ByVal a As Variant) As String
    Dim lb As Long, ub As Long
    lb = LBound(a): ub = UBound(a)
    If ub < lb Then
        ArrDesc = lb & ".." & ub
    Else
        ArrDesc = lb & ".." & ub & ":" & Join(a, "/")
    End If
End Function

Public Function Probe() As String
    Dim p1 As String, p2 As String
    p1 = ArrDesc(Split("")) & "|" & ArrDesc(Split("a,b,c", ",", 0)) & "|" & ArrDesc(Split("a,b,c", ",", 1)) & "|" & ArrDesc(Split("a,b,c", ",", 2))
    p2 = ArrDesc(Split("abc", "")) & "|" & ArrDesc(Split("aAb", "a", -1, vbBinaryCompare)) & "|" & ArrDesc(Split("aAb", "a", -1, vbTextCompare))
    Probe = "8|" & p1 & "||" & p2
End Function
