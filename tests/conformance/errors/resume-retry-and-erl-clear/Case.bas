Attribute VB_Name = "Case"
Option Explicit
Private Function RetryDiv() As String
    Dim denom As Long, res As Long, logStr As String
    denom = 0
    On Error GoTo FixZero
10  res = 42 \ denom
    logStr = logStr & "res=" & CStr(res)
    On Error GoTo 0
    RetryDiv = logStr
    Exit Function
FixZero:
    logStr = logStr & "err=" & CStr(Err.Number) & "@L" & CStr(Erl) & ","
    denom = 7
    Resume
End Function

Private Function DoubleHandler() As String
    Dim s As String
    On Error GoTo FirstH
    Err.Raise 501
    Exit Function
FirstH:
    s = "h1=" & CStr(Err.Number)
    On Error GoTo -1
    On Error GoTo SecondH
    Err.Raise 502
    Exit Function
SecondH:
    DoubleHandler = s & "|h2=" & CStr(Err.Number)
End Function

Public Function Probe() As String
    Probe = "8|" & RetryDiv() & "|" & DoubleHandler()
End Function
