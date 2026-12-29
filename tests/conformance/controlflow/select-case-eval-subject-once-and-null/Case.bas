Attribute VB_Name = "Case"
Option Explicit

Private mCalls As Long

Private Function NextSubj() As Long
    mCalls = mCalls + 1
    NextSubj = 3
End Function

Public Function Probe() As String
    mCalls = 0
    Dim r1 As String
    Select Case NextSubj()
        Case 1: r1 = "1"
        Case 2: r1 = "2"
        Case 3: r1 = "3"
        Case Else: r1 = "else"
    End Select
    Dim nv As Variant: nv = Null
    Dim r2 As String
    Select Case nv
        Case Null: r2 = "null"
        Case 0: r2 = "zero"
        Case Else: r2 = "else"
    End Select
    Probe = "8|" & r1 & ":calls=" & mCalls & "|" & r2
End Function
