Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    Dim zero As Long
    On Error Resume Next
    If 1 / zero Then
        s = s & "then "
    Else
        s = s & "else "
    End If
    If zero = 1 Then
        s = s & "first "
    ElseIf 1 / zero Then
        s = s & "elseif "
    Else
        s = s & "last "
    End If
    If 1 / zero Then s = s & "inline-then" Else s = s & "inline-else"
    s = s & " " & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
