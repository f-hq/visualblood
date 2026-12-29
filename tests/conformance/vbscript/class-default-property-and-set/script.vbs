Option Explicit
Dim logStr
logStr = ""
Class Holder
    Private mVal
    Private mChild
    Private Sub Class_Initialize()
        logStr = logStr & "init;"
        Set mChild = Nothing
    End Sub
    Private Sub Class_Terminate()
        logStr = logStr & "term(" & mVal & ");"
    End Sub
    Public Default Property Get Value()
        Value = mVal
    End Property
    Public Property Let Value(v)
        mVal = v
    End Property
    Public Property Get Child()
        Set Child = mChild
    End Property
    Public Property Set Child(o)
        Set mChild = o
    End Property
End Class
Dim a, b
Set a = New Holder
Set b = New Holder
a.Value = "outer"
b.Value = "inner"
Set a.Child = b
WScript.Echo a & "|" & a.Child & "|" & (b.Child Is Nothing)
Set a = Nothing
Set b = Nothing
WScript.Echo logStr
