Option Explicit
Dim log
log = ""
Class Box140
    Private mVal
    Private Sub Class_Initialize()
        log = log & "I,"
    End Sub
    Private Sub Class_Terminate()
        log = log & "T,"
    End Sub
    Public Default Property Get Value()
        Value = mVal
    End Property
    Public Property Let Value(v)
        mVal = v
    End Property
    Public Function SameAs(other)
        SameAs = (Me Is other)
    End Function
End Class
Dim b, s, eq
Set b = New Box140
b.Value = "hi"
s = b
eq = b.SameAs(b)
Set b = Nothing
WScript.Echo s & "|" & eq & "|" & log
