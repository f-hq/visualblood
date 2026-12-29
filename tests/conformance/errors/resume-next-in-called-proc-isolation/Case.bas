Attribute VB_Name = "Case"
Option Explicit

Private Sub SwallowInside()
    On Error Resume Next
    Dim x As Long: x = 1 / 0
End Sub

Private Sub BubbleUp()
    Dim x As Long: x = 1 / 0
End Sub

Public Function Probe() As String
    Dim log As String
    On Error GoTo Catch1
    SwallowInside
    log = log & "afterSwallow=" & Err.Number
    BubbleUp
    log = log & "|unreachable"
    GoTo Done
Catch1:
    log = log & "|caught=" & Err.Number
    Resume Done
Done:
    Probe = "8|" & log
End Function
