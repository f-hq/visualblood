Option Explicit
Class Inner
    Public X
    Public Function DoubleX()
        DoubleX = X * 2
    End Function
End Class
Class Outer
    Public Kid
    Public Label
End Class
Dim o, i
Set o = New Outer: Set i = New Inner
i.X = 7: Set o.Kid = i: o.Label = "top"
With o
    .Label = .Label & "!"
    With .Kid
        .X = .X + 5
        WScript.Echo .X & "|" & .DoubleX()
    End With
    WScript.Echo .Label & "|" & .Kid.X
End With
