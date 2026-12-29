Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Private Function Classify(ByVal s As String) As String
    Select Case s
        Case "alpha", "BETA"
            Classify = "exact"
        Case "a" To "c"
            Classify = "ac"
        Case Is >= "m"
            Classify = "m+"
        Case Else
            Classify = "other"
    End Select
End Function

Public Function Probe() As String
    Dim res As String
    res = Classify("ALPHA") & "," & Classify("beta") & "," & Classify("Ball") & "," & Classify("D") & "," & Classify("Mid")
    Dim n As Long, hit As String
    For n = 0 To 5
        Select Case n
            Case 1 To 3, 5
                hit = hit & "A"
            Case 2 To 4
                hit = hit & "B"
            Case Else
                hit = hit & "C"
        End Select
    Next n
    Probe = "8|" & res & "|" & hit
End Function
