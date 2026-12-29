Attribute VB_Name = "Case"
Option Explicit

Private mCalls As Long

Private Function NextVal(ByVal v As Long) As Long
    mCalls = mCalls + 1
    NextVal = v
End Function

Private Function ClassifyNum(ByVal n As Long) As String
    Select Case NextVal(n)
        Case 1 To 5, 10
            ClassifyNum = "low"
        Case Is >= 20
            ClassifyNum = "high"
        Case Else
            ClassifyNum = "other"
    End Select
End Function

Private Function ClassifyStr(ByVal s As String) As String
    Select Case s
        Case "a" To "m"
            ClassifyStr = "am"
        Case "n" To "z"
            ClassifyStr = "nz"
        Case Else
            ClassifyStr = "other"
    End Select
End Function

Public Function Probe() As String
    mCalls = 0
    Probe = "8|" & ClassifyNum(3) & "," & ClassifyNum(10) & "," & ClassifyNum(15) & "," & ClassifyNum(25) & _
            "|calls=" & mCalls & "|" & ClassifyStr("d") & "," & ClassifyStr("t") & "," & ClassifyStr("A")
End Function
