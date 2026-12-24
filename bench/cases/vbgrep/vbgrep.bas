Attribute VB_Name = "VbGrep"
Option Explicit

' grep -F -c in Visual Basic, because why not.
' Counts the lines of a text that contain a needle.
Public Function CountMatches(ByVal text As String, ByVal needle As String) As Long
    Dim pos As Long
    Dim count As Long

    pos = InStr(1, text, needle)
    Do While pos > 0
        count = count + 1
        ' One match is enough for a line, so go on after its end.
        pos = InStr(pos, text, vbLf)
        If pos = 0 Then Exit Do
        pos = InStr(pos + 1, text, needle)
    Loop
    CountMatches = count
End Function
