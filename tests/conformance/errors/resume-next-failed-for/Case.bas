Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long
    Dim n As Long
    Dim zero As Long
    Dim s As String
    i = 7
    On Error Resume Next
    For i = 1 To 1 / zero
        n = n + 1
        If n >= 5 Then Exit For
    Next i
    s = CStr(n) & "," & CStr(i) & "," & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
