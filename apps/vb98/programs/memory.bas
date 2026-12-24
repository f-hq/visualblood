' Doubles a text until the memory is full.
Sub Main()
    Dim s As String
    On Error Resume Next
    s = "blood "
    Do
        s = s & s
    Loop
End Sub
