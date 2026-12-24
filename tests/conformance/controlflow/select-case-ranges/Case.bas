Attribute VB_Name = "Case"
Option Explicit

Private Function Classify(ByVal n As Long) As String
    Select Case n
        Case 1 To 5
            Classify = "low"
        Case Is > 10
            Classify = "high"
        Case Else
            Classify = "other"
    End Select
End Function

Public Function Probe() As String
    Dim s As String
    s = Classify(3) & "," & Classify(7) & "," & Classify(15)
    Probe = CStr(VarType(s)) & "|" & s
End Function
