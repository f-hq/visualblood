Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    Dim zero As Long
    On Error Resume Next
    Select Case 1 / zero
        Case 0
            s = s & "zero "
        Case 1
            s = s & "one "
        Case Else
            s = s & "else "
    End Select
    s = s & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
