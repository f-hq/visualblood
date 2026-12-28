Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim trace As String
    Dim n As Long
    n = 1
    GoSub OuterSub
    trace = trace & "after=" & n
    Probe = "8|" & trace
    Exit Function
OuterSub:
    trace = trace & "o1(" & n & "),"
    n = n + 10
    GoSub InnerSub
    trace = trace & "o2(" & n & "),"
    Return
InnerSub:
    trace = trace & "in(" & n & "),"
    n = n * 2
    Return
End Function
