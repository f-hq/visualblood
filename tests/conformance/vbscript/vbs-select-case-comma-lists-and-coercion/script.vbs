Option Explicit
Function ClassifyNum(v)
    Select Case v
        Case 1, 2, 3
            ClassifyNum = "small"
        Case 10 + 5, 20
            ClassifyNum = "big"
        Case Else
            ClassifyNum = "other"
    End Select
End Function
Function ClassifyStr(v)
    Select Case v
        Case "a", "b"
            ClassifyStr = "ab"
        Case Else
            ClassifyStr = "other"
    End Select
End Function
Function ClassifyMismatch(v)
    On Error Resume Next
    Err.Clear
    Select Case v
        Case 1, 2, 3
            ClassifyMismatch = "hit"
        Case Else
            ClassifyMismatch = "else"
    End Select
    If Err.Number <> 0 Then ClassifyMismatch = "E" & Err.Number
End Function
WScript.Echo ClassifyNum(2) & "|" & ClassifyNum(15) & "|" & ClassifyNum(99) & "|" & ClassifyStr("b") & "|" & ClassifyStr("B") & "|" & ClassifyMismatch("b")
