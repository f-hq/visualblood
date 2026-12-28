Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim c As New Collection
    c.Add 10: c.Add 20: c.Add 30
    Dim outerSum As Long, item As Variant, j As Long
    For Each item In c
        For j = 1 To 5
            If j = 3 Then Exit For
            outerSum = outerSum + CLng(item) + j
        Next j
    Next item
    Dim dSum As Long, k As Long
    For k = 1 To 3
        Dim w As Long: w = 0
        Do While w < 10
            w = w + 1
            If w = 2 Then Exit Do
            dSum = dSum + k * 10 + w
        Loop
    Next k
    Probe = "8|" & CStr(outerSum) & "|" & CStr(dSum)
End Function
