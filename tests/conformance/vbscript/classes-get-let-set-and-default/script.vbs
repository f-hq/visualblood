Option Explicit
Class Box
    Private mVal
    Private mChild
    Private Sub Class_Initialize()
        mVal = "init"
    End Sub
    Public Default Property Get Value()
        Value = mVal
    End Property
    Public Property Let Value(ByVal v)
        mVal = v
    End Property
    Public Property Set Child(ByVal obj)
        Set mChild = obj
    End Property
    Public Property Get Child()
        Set Child = mChild
    End Property
    Public Function Describe()
        Describe = Me.Value & "/" & mChild
    End Function
End Class

Dim a, b
Set a = New Box
Set b = New Box
WScript.Echo a
a.Value = "outer"
b.Value = "inner"
Set a.Child = b
WScript.Echo a & "|" & a.Child & "|" & a.Describe()
