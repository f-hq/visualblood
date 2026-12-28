Attribute VB_Name = "Case"
Option Explicit

Private Sub InnerBoom()
    Dim x As Long
    x = 1 / 0
End Sub

Private Sub InnerSilent()
    On Error Resume Next
    Dim x As Long
    x = 1 / 0
End Sub

Private Function RetryDiv() As String
    Dim denom As Long
    Dim caught As Long
    Dim x As Long
    On Error GoTo Handler
    denom = 0
    x = 10 / denom
    RetryDiv = "ok:" & x & ":" & caught & ":" & Err.Number
    Exit Function
Handler:
    caught = Err.Number
    denom = 2
    Resume
End Function

Public Function Probe() As String
    Dim log As String
    On Error GoTo CatchOuter
    InnerBoom
    log = log & "unreachable"
    GoTo AfterOuter
CatchOuter:
    log = log & "outer:" & Err.Number
    Resume AfterOuter
AfterOuter:
    log = log & "|after:" & Err.Number
    On Error GoTo 0
    InnerSilent
    log = log & "|silent:" & Err.Number
    log = log & "|retry:" & RetryDiv()
    Probe = log
End Function
