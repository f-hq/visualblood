Attribute VB_Name = "Case"
Option Explicit

Private mTries As Long

Private Sub RetryWork()
    On Error GoTo Handler
    Dim d As Long: d = 0
    mTries = mTries + 1
    If mTries < 3 Then
        Dim z As Long: z = 1 \ d
    End If
    Exit Sub
Handler:
    Resume Next
End Sub

Public Function Probe() As String
    mTries = 0
    RetryWork
    Dim eAfter As Long: eAfter = Err.Number
    Probe = "8|tries=" & mTries & "|after=" & eAfter
End Function
