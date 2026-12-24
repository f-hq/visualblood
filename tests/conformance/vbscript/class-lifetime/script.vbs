Class Item
    Public Name, Link
    Private Sub Class_Initialize()
        Name = "new"
        WScript.Echo "init"
    End Sub
    Private Sub Class_Terminate()
        WScript.Echo "end " & Name
    End Sub
End Class
Function Make(n)
    Set Make = New Item
    Make.Name = n
End Function
Sub Locals()
    Dim first, second
    Set first = Make("first")
    Set second = Make("second")
    WScript.Echo "leaving"
End Sub
Locals
WScript.Echo Make("t1").Name & Make("t2").Name
Dim z, a
Set z = Make("z")
Set a = Make("a")
Set a = Make("b")
Set z.Link = a
Set a.Link = z
WScript.Echo "script ends"
