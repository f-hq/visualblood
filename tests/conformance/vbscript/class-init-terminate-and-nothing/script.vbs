Option Explicit
Dim log
log = ""
Class Tracker
    Public Name
    Private Sub Class_Initialize()
        log = log & "init;"
    End Sub
    Private Sub Class_Terminate()
        log = log & "term:" & Name & ";"
    End Sub
End Class
Sub RunScope()
    Dim a, b
    Set a = New Tracker
    a.Name = "A"
    Set b = a
    Set a = Nothing
    log = log & "mid;"
    Set b = Nothing
    log = log & "after;"
End Sub
RunScope
WScript.Echo log
