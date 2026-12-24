Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As FailingItem
    Dim s As String
    On Error Resume Next
    Set a = New FailingItem
    s = CStr(Err.Number) & " " & CStr(a Is Nothing) & " " & CStr(FailCount)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
