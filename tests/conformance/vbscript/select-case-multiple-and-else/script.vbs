Option Explicit
Function ClassifyNum(x)
    Select Case x
        Case 1, 3, 5
            ClassifyNum = "odd-small"
        Case 2, 4
            ClassifyNum = "even-small"
        Case Else
            Select Case True
                Case x < 0
                    ClassifyNum = "neg"
                Case Else
                    ClassifyNum = "big"
            End Select
    End Select
End Function
Function ClassifyStr(s)
    Select Case s
        Case "hi", "hello"
            ClassifyStr = "greet"
        Case "bye", "later"
            ClassifyStr = "farewell"
        Case Else
            ClassifyStr = "other"
    End Select
End Function
WScript.Echo ClassifyNum(3) & "|" & ClassifyNum(4) & "|" & ClassifyNum(-2) & "|" & ClassifyNum(99)
WScript.Echo ClassifyStr("hi") & "|" & ClassifyStr("later") & "|" & ClassifyStr("z")
