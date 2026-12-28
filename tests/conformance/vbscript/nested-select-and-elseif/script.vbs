Option Explicit
Function Classify(ByVal x)
    If x < 0 Then
        Classify = "neg"
    ElseIf x = 0 Then
        Classify = "zero"
    Else
        Select Case x
            Case 1, 2
                Classify = "small"
            Case 3, 4, 5
                Classify = "mid"
            Case Else
                Classify = "big"
        End Select
    End If
End Function
Dim r
If 1 < 2 Then r = "yes" Else r = "no"
WScript.Echo Classify(-3) & "|" & Classify(0) & "|" & Classify(2) & "|" & Classify(4) & "|" & Classify(9) & "|" & r
