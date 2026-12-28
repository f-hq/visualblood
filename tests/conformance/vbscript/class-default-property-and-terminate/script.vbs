Option Explicit
Dim log
log = ""
Class Box
    Private mVal
    Private Sub Class_Initialize()
        log = log & "init;"
        mVal = 10
    End Sub
    Private Sub Class_Terminate()
        log = log & "term(" & mVal & ");"
    End Sub
    Public Default Property Get Value()
        Value = mVal
    End Property
    Public Property Let Value(v)
        mVal = v
    End Property
End Class
Dim b
Set b = New Box
log = log & "get=" & b & ";"
b.Value = 42
log = log & "after=" & b & ";"
Set b = Nothing
WScript.Echo log
