Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, j As Long, s As String
    For i = 1 To 3
        j = 0
        Do
            j = j + 1
            If j = 2 Then Exit Do
        Loop While j < 5
        s = s & i & ":" & j & ";"
    Next i
    Dim w As Long, sw As String
    While w < 3
        sw = sw & w
        w = w + 1
    Wend
    Dim u As Long: u = 5
    Dim su As String
    Do
        su = su & u
        u = u + 1
    Loop Until u >= 5
    Probe = "8|" & s & "|" & sw & "|" & su
End Function
