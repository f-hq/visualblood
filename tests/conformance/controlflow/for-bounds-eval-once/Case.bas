Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, lim As Long, stp As Long
    Dim a As String, b As String
    lim = 5
    stp = 1
    For i = 1 To lim Step stp
        a = a & CStr(i) & ","
        lim = 2
        stp = 3
    Next i
    Dim j As Long, endVal As Long
    endVal = 10
    For j = 1 To endVal Step 2
        b = b & CStr(j) & ","
        If j = 3 Then j = 7
    Next j
    Probe = "8|" & a & "|" & CStr(i) & "|" & b & "|" & CStr(j)
End Function
