Option Explicit
Dim gCalls
gCalls = 0
Function Sel(x)
    gCalls = gCalls + 1
    Sel = x
End Function

Function Fib(n)
    If n <= 1 Then
        Fib = n
    Else
        Fib = Fib(n - 1) + Fib(n - 2)
    End If
End Function

Dim hit
Select Case Sel(3)
    Case 1, 2
        hit = "low"
    Case 3, 4
        hit = "mid"
    Case Else
        hit = "other"
End Select

Dim k, acc
k = 0: acc = 0
Do While k < 10
    k = k + 1
    If k = 5 Then Exit Do
    acc = acc + k
Loop
WScript.Echo hit & ":" & gCalls & "|" & Fib(10) & "|" & acc & ":" & k
