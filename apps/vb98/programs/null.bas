' Nobody knows it, so the sum is unknown.
Sub Main()
    Dim sum As Variant
    sum = Null + 1
    If IsNull(sum) Then sum = "<Null>"
    Debug.Print sum
End Sub
