Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = (1 Or 2 And 0) & "|" & (Not 1 And 3) & "|" & (True Xor True Eqv False) & "|" & (False Imp False Eqv True)
    Dim hi As Long: hi = &H80000000
    b = hi & "|" & (Not hi) & "|" & (Not -1&) & "|" & (hi And &H80000000) & "|" & (hi Xor -1&)
    Probe = "8|" & a & "||" & b
End Function
