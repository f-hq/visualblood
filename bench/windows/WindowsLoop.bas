Attribute VB_Name = "WindowsLoop"
Option Explicit

' Four times the case of the suite, so that a batch takes long enough to time.
Public Function LoopBatch() As Long
    Dim k As Long
    For k = 1 To 4
        LoopBatch = LoopSum(10007, 1009)
        If LoopBatch <> 70658252 Then Err.Raise 5
    Next k
End Function

Public Function LoopNothing() As Long
    LoopNothing = LoopSum(10007, 0)
End Function
