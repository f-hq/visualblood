Option Explicit
Class Box
    Public Val
    Private mChild
    Public Property Set Child(obj)
        Set mChild = obj
    End Property
    Public Property Get Child()
        Set Child = mChild
    End Property
    Public Function Self()
        Set Self = Me
    End Function
End Class
Dim a, b
Set a = New Box: a.Val = 10
Set b = New Box: b.Val = 25
Set a.Child = b
WScript.Echo (a.Self Is a) & "|" & (a.Child Is b) & "|" & a.Child.Val
Set a.Child = Nothing
WScript.Echo (a.Child Is Nothing) & "|" & IsObject(a.Child)
