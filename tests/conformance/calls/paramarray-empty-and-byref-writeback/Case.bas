Attribute VB_Name = "Case"
Option Explicit

Private Function CountArgs(ParamArray items() As Variant) As String
    CountArgs = LBound(items) & ".." & UBound(items)
End Function

Private Sub MutateFirst(ParamArray items() As Variant)
    items(0) = items(0) + 100
End Sub

Public Function Probe() As String
    Dim x As Long: x = 7
    MutateFirst x, 2
    Probe = "8|" & CountArgs() & "|" & CountArgs("a", 2, True) & "|x=" & x
End Function
