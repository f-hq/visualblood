Option Explicit
Dim log
log = ""
Class Item
    Public Name
    Private Sub Class_Initialize()
        log = log & "I;"
    End Sub
    Private Sub Class_Terminate()
        log = log & "T:" & Name & ";"
    End Sub
End Class

Sub RunScope()
    Dim a, b
    Set a = New Item: a.Name = "A"
    Set b = New Item: b.Name = "B"
    Set a = Nothing
    log = log & "mid;"
End Sub

RunScope
Dim arr(1)
Set arr(0) = New Item: arr(0).Name = "X"
Set arr(1) = New Item: arr(1).Name = "Y"
Erase arr
WScript.Echo log
