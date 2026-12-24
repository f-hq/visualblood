Attribute VB_Name = "WindowsGrep"
Option Explicit

' A hundred searches of the whole log. CountMatches takes the text ByVal, as vbgrep.bas declares it.
Public Function GrepBatch(ByVal text As String, ByVal needle As String) As Long
    Dim k As Long
    For k = 1 To 100
        GrepBatch = CountMatches(text, needle)
        If GrepBatch <> 502 Then Err.Raise 5
    Next k
End Function

Public Function GrepNothing(ByVal text As String, ByVal needle As String) As Long
    GrepNothing = 0
End Function
