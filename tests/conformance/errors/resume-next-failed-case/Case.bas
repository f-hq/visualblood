Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    Dim zero As Long
    On Error Resume Next
    Select Case 5
        Case 1 / zero
            s = s & "failed "
        Case 5
            s = s & "five "
        Case Else
            s = s & "else "
    End Select
    s = s & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
