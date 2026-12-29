Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, log1 As String
    For i = 1 To 5 Step 2
        log1 = log1 & i & ","
        If i = 1 Then i = 2
    Next i
    Dim log2 As String
    For i = 5 To 1 Step -2
        log2 = log2 & i & ","
    Next i
    Dim log3 As String
    For i = 1 To 0
        log3 = log3 & i
    Next i
    Dim arr As Variant: arr = Array(10, 20)
    Dim elem As Variant
    For Each elem In arr
        elem = elem + 1
    Next elem
    Probe = "8|" & log1 & "end=" & i & "|" & log2 & "|empty=" & Len(log3) & "|arr=" & arr(0) & "," & arr(1)
End Function
