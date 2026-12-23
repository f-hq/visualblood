Option Explicit

Private Function Fibonacci(ByVal n As Long) As Long
    If n < 2 Then
        Fibonacci = n
    Else
        Fibonacci = Fibonacci(n - 1) + Fibonacci(n - 2)
    End If
End Function

Public Sub Main()
    Debug.Print Fibonacci(10)
End Sub
