Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, lim As Long, st As Long, s1 As String
    lim = 6: st = 2
    For i = 1 To lim Step st
        s1 = s1 & i & ","
        lim = 100
        st = 1
    Next i
    Dim j As Long, s2 As String
    For j = 5 To 1 Step -2
        s2 = s2 & j & ","
    Next j
    Dim k As Long, s3 As String
    For k = 1 To 10
        If k = 4 Then Exit For
        s3 = s3 & k & ","
    Next k
    Dim d As Double, s4 As String
    For d = 0.5 To 2# Step 0.5
        s4 = s4 & CStr(d) & ","
    Next d
    Probe = "8|" & s1 & "end=" & i & "|" & s2 & "end=" & j & "|" & s3 & "exit=" & k & "|" & s4 & "end=" & CStr(d)
End Function
