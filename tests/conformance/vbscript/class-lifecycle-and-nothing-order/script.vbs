Option Explicit
Dim trace
Class Node
    Public Tag
    Private Sub Class_Initialize()
        trace = trace & "I;"
    End Sub
    Private Sub Class_Terminate()
        trace = trace & "T(" & Tag & ");"
    End Sub
End Class

Sub RunScope()
    Dim a, b
    Set a = New Node: a.Tag = "A"
    Set b = New Node: b.Tag = "B"
    Set a = Nothing
End Sub

trace = ""
RunScope
WScript.Echo trace
