Option Explicit
Class Holder
    Private mVal
    Public Label
    Public Sub Init(l, v)
        Label = l
        mVal = v
    End Sub
    Public Default Property Get Value()
        Value = mVal
    End Property
End Class

Dim a, b
Set a = New Holder: a.Init "A", 42
Set b = New Holder: b.Init "B", 99
Dim out
With a
    out = .Label & ":" & .Value
    With b
        out = out & "|" & .Label & ":" & .Value
    End With
    out = out & "|" & .Label
End With
WScript.Echo out & "|" & CStr(a) & "|" & (a Is a) & "|" & (a Is b) & "|" & (a Is Nothing)
Set a = Nothing
WScript.Echo (a Is Nothing)
