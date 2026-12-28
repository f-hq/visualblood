Option Explicit
Class Bag
    Private mVals(2)
    Public Default Property Get Item(k)
        Item = mVals(k)
    End Property
    Public Property Let Item(k, v)
        mVals(k) = v
    End Property
End Class
Dim b: Set b = New Bag
b(0) = "alpha"
b(2) = "gamma"
WScript.Echo b(0) & "|" & IsEmpty(b(1)) & "|" & b(2)
