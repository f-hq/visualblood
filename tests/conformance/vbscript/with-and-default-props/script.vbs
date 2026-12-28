Option Explicit
Class Box
    Private v
    Public Tag
    Public Default Property Get Value()
        Value = v
    End Property
    Public Property Let Value(x)
        v = x
    End Property
End Class

Dim b
Set b = New Box
With b
    .Tag = "ok"
    .Value = 42
End With
WScript.Echo TypeName(b) & "|" & b.Tag & "|" & b & "|" & (b + 8) & "|" & IsObject(b) & "|" & (b Is Nothing)
Set b = Nothing
WScript.Echo (b Is Nothing) & "|" & TypeName(b)
