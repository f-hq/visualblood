Attribute VB_Name = "WindowsClasses"
Option Explicit

Public Function ClassBatch() As Long
    ClassBatch = AccountRounds(2000)
End Function

' The same program without the work, to measure what starting it costs.
Public Function ClassNothing() As Long
    ClassNothing = AccountRounds(0)
End Function
