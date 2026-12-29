Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim lim As Long: lim = 4
    Dim stp As Long: stp = 1
    Dim i As Long, s1 As String
    For i = 1 To lim Step stp
        s1 = s1 & i
        lim = 100
        stp = 50
    Next i
    Dim s2 As String, j As Long
    For j = 5 To 1 Step -2
        s2 = s2 & j
    Next j
    Dim s3 As String, k As Long
    For k = 5 To 1
        s3 = s3 & k
    Next k
    Dim x As Single, s4 As String
    For x = 0! To 1! Step 0.5!
        If Len(s4) > 0 Then s4 = s4 & ","
        s4 = s4 & CStr(x)
    Next x
    Probe = "8|" & s1 & ":" & i & "|" & s2 & ":" & j & "|[" & s3 & "]:" & k & "|" & s4 & ":" & CStr(x)
End Function
