Attribute VB_Name = "WindowsArrays"
Option Explicit

Public Function ArrayBatch() As Long
    ArrayBatch = ArrayRounds(4000)
End Function

' The same program without the work, to measure what starting it costs.
Public Function ArrayNothing() As Long
    ArrayNothing = ArrayRounds(0)
End Function
