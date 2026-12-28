Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim tries As Long, denom As Long, q As Long
    Dim log As String
    denom = 0
    On Error GoTo RetryHandler
    q = 20 \ denom
    log = "q=" & CStr(q) & ",t=" & CStr(tries) & ",e=" & CStr(Err.Number)

    On Error GoTo NextHandler
    q = 1 \ 0
    log = log & "|afterNext=" & CStr(Err.Number)

    On Error GoTo LabelHandler
    q = 1 \ 0
    log = log & "|skip"
AfterLabel:
    log = log & "|lbl=" & CStr(Err.Number)
    Probe = "8|" & log
    Exit Function

RetryHandler:
    tries = tries + 1
    denom = 4
    Resume

NextHandler:
    log = log & "|nh=" & CStr(Err.Number)
    Resume Next

LabelHandler:
    log = log & "|lh=" & CStr(Err.Number)
    Resume AfterLabel
End Function
