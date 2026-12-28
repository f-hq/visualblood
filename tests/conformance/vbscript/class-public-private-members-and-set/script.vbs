Option Explicit
Class Node
    Public Label
    Private mNext
    Private Sub Class_Initialize()
        Set mNext = Nothing
    End Sub
    Public Property Set NextNode(n)
        Set mNext = n
    End Property
    Public Property Get NextNode()
        Set NextNode = mNext
    End Property
End Class
Dim a, b
Set a = New Node
Set b = New Node
a.Label = "first"
b.Label = "second"
Set a.NextNode = b
WScript.Echo a.Label & "->" & a.NextNode.Label & "|" & (a.NextNode Is b) & "|" & (b.NextNode Is Nothing)
