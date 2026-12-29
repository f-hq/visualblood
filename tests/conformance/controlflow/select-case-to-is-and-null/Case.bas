Attribute VB_Name = "Case"
Option Explicit

Private Function Classify(ByVal v As Variant) As String
    Select Case v
        Case Null
            Classify = "null"
        Case Is < 0
            Classify = "neg"
        Case 0, 1 To 3
            Classify = "small"
        Case "b" To "d"
            Classify = "midstr"
        Case Else
            Classify = "else"
    End Select
End Function

Public Function Probe() As String
    Probe = "8|" & Classify(Null) & "|" & Classify(-5) & "|" & Classify(0) & "|" & Classify(2) & "|" & Classify("c") & "|" & Classify("e")
End Function
