Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, j As Long, k As Long, total As Long
    For i = 1 To 3
        For j = 1 To 2
            total = total + i * 10 + j
        Next j, i
    Dim seq As String
    For i = 2 To 1 Step -1
        For j = 1 To 2
            For k = 1 To 2
                If j = 2 And k = 2 Then Exit For
                seq = seq & i & j & k & ","
            Next k, j, i
    Dim s As Long, v As Variant
    For i = 1 To 2
        For Each v In Array(10, 20)
            s = s + i + v
        Next v, i
    Probe = "8|" & total & "|" & seq & "|" & s
End Function
