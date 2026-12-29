Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim trace As String
    On Error Resume Next
    GoSub SubA
    trace = trace & "end:" & Err.Number
    Probe = "8|" & trace
    Exit Function
SubA:
    trace = trace & "A1;"
    GoSub SubB
    trace = trace & "A2;"
    Return
SubB:
    trace = trace & "B1;"
    Dim z As Long: z = 1 \ 0
    trace = trace & "Berr=" & Err.Number & ";"
    Err.Clear
    Return
End Function
