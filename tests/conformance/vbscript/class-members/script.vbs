Class Account
    Public Owner
    Private cents, log(2)
    Public Property Get Balance
        Balance = cents / 100
    End Property
    Public Property Let Balance(amount)
        cents = amount * 100
    End Property
    Public Default Function Fee(rate)
        Fee = cents * rate
    End Function
    Public Sub Note(at, text)
        log(at) = text
        Show at
    End Sub
    Private Sub Show(at)
        WScript.Echo Owner & ": " & log(at)
    End Sub
    Public Function Self()
        Set Self = Me
    End Function
End Class
Dim a, b
Set a = New Account
a.Owner = "Ann"
a.Balance = 12.5
WScript.Echo a.Balance, a(2), a.Fee(3), TypeName(a), IsObject(a)
a.Note 1, "hi"
Set b = a
With b
    .Owner = "Bob"
    .Note 2, "there"
End With
WScript.Echo a.Owner, a Is b, a.Self Is b, b Is Nothing
On Error Resume Next
a.Show 1
WScript.Echo Err.Number, Err.Description
Err.Clear
WScript.Echo a.cents
WScript.Echo Err.Number
Err.Clear
a.Fee = 1
WScript.Echo Err.Number, Err.Description
Err.Clear
Set b = New Missing
WScript.Echo Err.Number, Err.Description
Err.Clear
Set b = Nothing
b.Note 1, 2
WScript.Echo Err.Number, Err.Description
Err.Clear
b = b + 1
WScript.Echo Err.Number, Err.Description
