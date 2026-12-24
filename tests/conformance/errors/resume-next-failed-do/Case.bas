Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n As Long
    Dim m As Long
    Dim zero As Long
    Dim s As String
    On Error Resume Next
    Do While 1 / zero
        n = n + 1
        If n >= 3 Then Exit Do
    Loop
    Do
        m = m + 1
        If m >= 3 Then Exit Do
    Loop Until 1 / zero
    s = CStr(n) & "," & CStr(m) & "," & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
