' Two brackets protect a variable.
Sub Increment(ByRef n As Long)
    n = n + 1
End Sub

Sub Main()
    Dim a As Long, b As Long
    a = 10
    b = 10
    Increment a
    Increment (b)
    Debug.Print a & " and " & b
End Sub
