Attribute VB_Name = "Case"
Option Explicit

Private Function IsEven(ByVal n As Long) As Boolean
    If n = 0 Then IsEven = True Else IsEven = IsOdd(n - 1)
End Function

Private Function IsOdd(ByVal n As Long) As Boolean
    If n = 0 Then IsOdd = False Else IsOdd = IsEven(n - 1)
End Function

Private Function CountCalls(ByVal n As Long) As Long
    Static calls As Long
    calls = calls + 1
    If n <= 1 Then
        CountCalls = calls
    Else
        CountCalls = CountCalls(n - 1)
    End If
End Function

Public Function Probe() As String
    Probe = "8|" & IsEven(10) & "|" & IsEven(7) & "|" & IsOdd(7) & "|" & CountCalls(4) & "|" & CountCalls(2)
End Function
