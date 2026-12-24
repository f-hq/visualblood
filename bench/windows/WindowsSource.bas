Attribute VB_Name = "WindowsSource"
Option Explicit

' Sixty searches of one large source file. It has many matches, so CountMatches runs many loops.
Public Function SourceBatch(ByVal text As String, ByVal needle As String) As Long
    Dim k As Long
    For k = 1 To 60
        SourceBatch = CountMatches(text, needle)
        If SourceBatch <> 10224 Then Err.Raise 5
    Next k
End Function

Public Function SourceNothing(ByVal text As String, ByVal needle As String) As Long
    SourceNothing = 0
End Function
