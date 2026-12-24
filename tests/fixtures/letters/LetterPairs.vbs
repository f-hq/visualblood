' Prints every character of the first Unicode plane that UCase or LCase changes.
' The engine has no ChrW yet, so only cscript.exe runs this script.
Option Explicit

Function Changed(toUpper)
    Dim i, c, u, s
    For i = 1 To 65535
        c = ChrW(i)
        If toUpper Then u = UCase(c) Else u = LCase(c)
        If Len(u) <> 1 Then
            s = s & " " & Hex(i) & ">length" & Len(u)
        ElseIf AscW(u) <> AscW(c) Then
            s = s & " " & Hex(i) & ">" & Hex(AscW(u) And 65535)
        End If
    Next
    Changed = s
End Function

WScript.Echo "upper" & Changed(True)
WScript.Echo "lower" & Changed(False)
