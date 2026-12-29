Option Explicit
Dim gLog
gLog = ""

Class Tracked
    Public Tag
    Private Sub Class_Initialize()
        gLog = gLog & "init;"
    End Sub
    Private Sub Class_Terminate()
        gLog = gLog & "term:" & Tag & ";"
    End Sub
End Class

Sub RunScope()
    Dim a, b
    Set a = New Tracked: a.Tag = "A"
    Set b = New Tracked: b.Tag = "B"
    Set a = Nothing
    gLog = gLog & "mid;"
End Sub

RunScope
WScript.Echo gLog
