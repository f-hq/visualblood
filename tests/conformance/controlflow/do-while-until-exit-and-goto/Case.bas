Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, s1 As Long, s2 As Long, s3 As Long, s4 As Long
    i = 0: s1 = 0
    Do While i < 4
        i = i + 1
        s1 = s1 + i
    Loop
    i = 0: s2 = 0
    Do
        i = i + 1
        s2 = s2 + i
    Loop Until i >= 3
    i = 0: s3 = 0
    While i < 5
        i = i + 1
        s3 = s3 + i
    Wend
    i = 0: s4 = 0
    Do
        i = i + 1
        If i = 3 Then GoTo Escaped
        s4 = s4 + i
    Loop
Escaped:
    Probe = "8|" & CStr(s1) & "|" & CStr(s2) & "|" & CStr(s3) & "|" & CStr(s4) & ":" & CStr(i)
End Function
