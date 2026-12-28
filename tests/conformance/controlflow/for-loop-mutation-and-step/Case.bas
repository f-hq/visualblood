Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, lim As Long, stp As Long
    lim = 4: stp = 1
    Dim log1 As String
    For i = 1 To lim Step stp
        log1 = log1 & CStr(i)
        lim = 10
        stp = 5
    Next i
    Dim after1 As Long: after1 = i

    Dim log2 As String
    For i = 1 To 6
        log2 = log2 & CStr(i)
        If i = 2 Then i = 4
    Next i

    Dim log3 As String
    For i = 5 To 1 Step -2
        log3 = log3 & CStr(i)
    Next i
    Dim after3 As Long: after3 = i

    Dim x As Double, cnt As Long
    For x = 0 To 1 Step 0.25
        cnt = cnt + 1
    Next x
    Probe = "8|" & log1 & ":" & CStr(after1) & "|" & log2 & "|" & log3 & ":" & CStr(after3) & "|" & CStr(cnt)
End Function
