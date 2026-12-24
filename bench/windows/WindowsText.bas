Attribute VB_Name = "WindowsText"
Option Explicit

Public Function TextBatch() As Long
    TextBatch = TransformText(100)
End Function

' The same program without the work, to measure what starting it costs.
Public Function TextNothing() As Long
    TextNothing = TransformText(0)
End Function
