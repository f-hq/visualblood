Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n As Long, a As Long, b As Long, c As Long, d As Long, w As Long
    n = 0: Do While n < 3: n = n + 1: a = a + n: Loop
    n = 0: Do Until n >= 3: n = n + 1: b = b + n: Loop
    n = 5: Do: c = c + 1: Loop While n < 3
    n = 5: Do: d = d + 1: Loop Until n >= 3
    n = 0: While n < 4: n = n + 1: w = w + n: Wend
    Dim outer As Long, inner As Long, j As Long
    outer = 0: inner = 0
    Do While outer < 3
        outer = outer + 1
        j = 0
        Do While j < 5
            j = j + 1
            inner = inner + 1
            If j = 2 Then Exit Do
        Loop
    Loop
    Probe = "8|" & a & "," & b & "," & c & "," & d & "," & w & "|" & outer & ":" & inner
End Function
