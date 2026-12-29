Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a(1 To 2, 1 To 3) As Long
    Dim r As Long, c As Long
    For r = 1 To 2
        For c = 1 To 3
            a(r, c) = r * 10 + c
        Next c
    Next r
    Dim v As Variant, s2 As String
    For Each v In a
        If Len(s2) > 0 Then s2 = s2 & ","
        s2 = s2 & CStr(v)
    Next v
    Dim b(0 To 1, 0 To 1, 0 To 1) As Long
    Dim i As Long, j As Long, k As Long
    For i = 0 To 1
        For j = 0 To 1
            For k = 0 To 1
                b(i, j, k) = i * 100 + j * 10 + k
            Next k
        Next j
    Next i
    Dim s3 As String
    For Each v In b
        If Len(s3) > 0 Then s3 = s3 & ","
        s3 = s3 & CStr(v)
    Next v
    Probe = "8|" & s2 & "|" & s3
End Function
