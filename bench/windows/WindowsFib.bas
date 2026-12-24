Attribute VB_Name = "WindowsFib"
Option Explicit

Public Function FibBatch() As Long
    FibBatch = Batch(20, 300)
End Function

' The same program without the work, to measure what starting it costs.
Public Function FibNothing() As Long
    FibNothing = Batch(20, 0)
End Function
