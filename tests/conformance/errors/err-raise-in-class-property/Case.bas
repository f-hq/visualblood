Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim g As New GuardProp
    Dim e1 As Long, s1 As String, d1 As String, e2 As Long
    On Error GoTo Catch1
    g.Age = -5
    GoTo After1
Catch1:
    e1 = Err.Number - vbObjectError
    s1 = Err.Source
    d1 = Err.Description
    Resume Next
After1:
    On Error Resume Next
    Err.Clear
    g.Age = 21
    e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(e1) & ":" & s1 & ":" & d1 & "|" & CStr(e2) & ":" & CStr(g.Age)
End Function
