Option Explicit
Dim calls
calls = 0
Function Pick(v)
    calls = calls + 1
    Pick = v
End Function
Function ClassifyNum(v)
    Select Case Pick(v)
        Case Null
            ClassifyNum = "null"
        Case 1, 2, 3
            ClassifyNum = "small"
        Case 10, 20
            ClassifyNum = "tens"
        Case Else
            ClassifyNum = "else"
    End Select
End Function
Function ClassifyStr(v)
    Select Case Pick(v)
        Case "a", "b"
            ClassifyStr = "ab"
        Case Else
            ClassifyStr = "other"
    End Select
End Function
WScript.Echo ClassifyNum(Null) & "|" & ClassifyNum(2) & "|" & ClassifyStr("b") & "|" & ClassifyNum(99) & "|calls=" & calls
