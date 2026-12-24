Option Explicit
' Stock of a small shop: a class, an array that grows, Select Case and errors.
Class Stock
    Public Name
    Private count_
    Private Sub Class_Initialize()
        count_ = 0
    End Sub
    Public Property Get Count()
        Count = count_
    End Property
    Public Sub Move(ByVal amount)
        If count_ + amount < 0 Then Err.Raise 5, "Stock", "only " & count_ & " " & Name & " left"
        count_ = count_ + amount
    End Sub
End Class

Dim items(), used, orders(5), order, pos, i
used = 0
ReDim items(0)

Function Find(name)
    Dim k
    For k = 0 To used - 1
        If items(k).Name = name Then
            Set Find = items(k)
            Exit Function
        End If
    Next
    ReDim Preserve items(used)
    Set items(used) = New Stock
    items(used).Name = name
    Set Find = items(used)
    used = used + 1
End Function

orders(0) = "candles +12"
orders(1) = "candles -5"
orders(2) = "mirrors +1"
orders(3) = "mirrors -2"
orders(4) = "candles -7"
orders(5) = "bats +3"
For Each order In orders
    pos = InStr(order, " ")
    On Error Resume Next
    Find(Left(order, pos - 1)).Move CLng(Mid(order, pos + 1))
    If Err.Number <> 0 Then
        WScript.Echo "refused " & order & ": " & Err.Number & " " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
Next

For i = 0 To UBound(items)
    Select Case items(i).Count
        Case 0
            WScript.Echo items(i).Name & ": sold out"
        Case 1, 2, 3
            WScript.Echo items(i).Name & ": last " & items(i).Count
        Case Else
            WScript.Echo items(i).Name & ": " & items(i).Count
    End Select
Next
WScript.Echo TypeName(items(0).Count), VarType(orders), "end"
