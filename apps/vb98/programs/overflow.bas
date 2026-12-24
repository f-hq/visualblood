' A Long has room, but nobody asks it.
Sub Main()
    Dim days As Long
    Dim a As Integer, b As Integer
    a = 2000
    b = 365
    On Error Resume Next
    days = a * b
    Debug.Print "Error " & Err.Number
End Sub
