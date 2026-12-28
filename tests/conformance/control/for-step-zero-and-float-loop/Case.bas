Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, s1 As Long
    For i = 1 To 5 Step 2
        s1 = s1 + i
    Next i
    Dim after1 As Long: after1 = i

    Dim s2 As Long
    For i = 5 To 1 Step -2
        s2 = s2 + i
    Next i
    Dim after2 As Long: after2 = i

    Dim s3 As Long
    For i = 5 To 1 Step 1
        s3 = s3 + 1
    Next i
    Dim after3 As Long: after3 = i

    Dim d As Double, cnt As Long
    For d = 0# To 1# Step 0.25
        cnt = cnt + 1
    Next d

    Dim ex As Long
    For i = 1 To 10
        If i = 4 Then Exit For
    Next i
    ex = i
    Probe = "8|" & s1 & ":" & after1 & "|" & s2 & ":" & after2 & "|" & s3 & ":" & after3 & "|" & cnt & ":" & d & "|ex=" & ex
End Function
