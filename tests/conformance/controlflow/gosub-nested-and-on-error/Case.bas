Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim trace As String
    trace = "A"
    GoSub OuterSub
    trace = trace & "Z"
    Probe = "8|" & trace
    Exit Function

OuterSub:
    trace = trace & "B"
    GoSub InnerSub
    trace = trace & "D"
    Return

InnerSub:
    On Error Resume Next
    Dim x As Long: x = 1 \ 0
    trace = trace & "C" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
    Return
End Function
