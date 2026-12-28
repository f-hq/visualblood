Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim m(1 To 2, 1 To 3) As Long
    m(1, 1) = 11: m(1, 2) = 12: m(1, 3) = 13
    m(2, 1) = 21: m(2, 2) = 22: m(2, 3) = 23
    Dim v As Variant
    Dim sArr As String: sArr = ""
    For Each v In m
        If Len(sArr) > 0 Then sArr = sArr & ","
        sArr = sArr & CStr(v)
    Next v

    Dim c As New Collection
    c.Add "a": c.Add "b": c.Add "c"
    Dim sCol As String: sCol = ""
    For Each v In c
        If v = "c" Then Exit For
        sCol = sCol & CStr(v)
    Next v

    Dim emp() As Long
    Dim cnt As Long: cnt = 0
    On Error Resume Next
    For Each v In emp
        cnt = cnt + 1
    Next v
    Dim empErr As Long: empErr = Err.Number
    On Error GoTo 0
    Probe = "8|" & sArr & "|" & sCol & "|" & CStr(cnt) & ":" & CStr(empErr)
End Function
