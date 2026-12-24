Option Explicit

Private Function Fibonacci(ByVal n As Long) As Long
    If n < 2 Then
        Fibonacci = n
    Else
        Fibonacci = Fibonacci(n - 1) + Fibonacci(n - 2)
    End If
End Function

Public Function Batch(ByVal n As Long, ByVal rounds As Long) As Long
    Dim i As Long
    Dim total As Long
    For i = 1 To rounds
        total = total + Fibonacci(n)
    Next i
    Batch = total
End Function

Public Sub Main()
    Debug.Print Batch(20, 100)
End Sub
