Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c1 As Long, c2 As Long, c3 As Long, c4 As Long
    Do
        c1 = c1 + 1
    Loop While False
    Do
        c2 = c2 + 1
    Loop Until True
    Do While False
        c3 = c3 + 1
    Loop
    Dim n As Long: n = 3
    While n > 0
        c4 = c4 + n
        n = n - 1
    Wend
    Probe = "8|" & c1 & "," & c2 & "," & c3 & "," & c4
End Function
