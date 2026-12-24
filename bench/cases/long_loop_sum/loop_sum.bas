Option Explicit

Public Function LoopSum(ByVal limit As Long, ByVal rounds As Long) As Long
    Dim r As Long
    Dim i As Long
    Dim acc As Long
    For r = 1 To rounds
        For i = 1 To limit
            If i > 5000 Then
                acc = acc + i
            Else
                acc = acc - i * 3 + 1
            End If
        Next i
    Next r
    LoopSum = acc
End Function

Public Sub Main()
    Debug.Print LoopSum(10007, 1009)
End Sub
