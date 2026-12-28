Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, s As String
    For i = 1 To 5 Step 2
        s = s & i & ","
        If i = 1 Then i = 2
    Next i
    s = s & "end=" & i

    Dim d As Double, ds As String
    For d = 0# To 1# Step 0.25
        ds = ds & CStr(d) & ";"
    Next d
    s = s & "|" & ds & "end=" & CStr(d)

    Dim k As Long, ks As String
    For k = 5 To 1 Step -2
        ks = ks & k & ","
    Next k
    s = s & "|" & ks & "end=" & k

    Dim z As Long, cnt As Long
    For z = 10 To 5 Step 1
        cnt = cnt + 1
    Next z
    s = s & "|" & cnt & ":" & z
    Probe = s
End Function
