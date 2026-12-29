Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim eBefore As Long, eAfter As Long, erlBefore As Long, erlAfter As Long
    On Error GoTo H
10  Dim x As Long: x = 1 \ 0
    Probe = "8|noerr"
    Exit Function
H:
    eBefore = Err.Number
    erlBefore = Erl
    On Error GoTo 0
    eAfter = Err.Number
    erlAfter = Erl
    Probe = "8|" & eBefore & "@" & erlBefore & "|" & eAfter & "@" & erlAfter
End Function
