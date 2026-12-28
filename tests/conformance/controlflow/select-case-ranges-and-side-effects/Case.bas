Attribute VB_Name = "Case"
Option Explicit

Private gHits As Long

Private Function NextVal(ByVal v As Long) As Long
    gHits = gHits + 1
    NextVal = v
End Function

Private Function Classify(ByVal x As Variant) As String
    Select Case x
        Case 1 To 3: Classify = "low"
        Case 4, 6 To 8: Classify = "mid"
        Case Is >= 10: Classify = "hi"
        Case "a" To "m": Classify = "am"
        Case Else: Classify = "other"
    End Select
End Function

Public Function Probe() As String
    gHits = 0
    Dim s1 As String
    Select Case NextVal(5)
        Case 1 To 4: s1 = "a"
        Case 5 To 9: s1 = "b"
        Case Else: s1 = "c"
    End Select
    Probe = "8|" & s1 & ":" & CStr(gHits) & "|" & Classify(2) & "," & Classify(4) & "," & Classify(7) & "," & Classify(10) & "," & Classify(5) & "," & Classify("cat") & "," & Classify(Null)
End Function
