Attribute VB_Name = "LetterPairs"
Option Explicit

' Prints every character of the first Unicode plane that UCase$ or LCase$ changes.
' The engine has no ChrW yet, so only Excel runs this module.

Private Function Changed(ByVal ToUpper As Boolean) As String
    Dim i As Long, c As String, u As String, s As String
    For i = 1 To &HFFFF&
        c = ChrW(i)
        If ToUpper Then u = UCase$(c) Else u = LCase$(c)
        If Len(u) <> 1 Then
            s = s & " " & Hex(i) & ">length" & Len(u)
        ElseIf AscW(u) <> AscW(c) Then
            s = s & " " & Hex(i) & ">" & Hex(AscW(u) And &HFFFF&)
        End If
    Next i
    Changed = s
End Function

Public Function Report() As String
    Report = "upper" & Changed(True) & vbCrLf & "lower" & Changed(False)
End Function
