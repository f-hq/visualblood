Attribute VB_Name = "Case"
Option Explicit

Private Function TestResumeRetry() As String
    Dim tries As Long, d As Long, r As Double
    On Error GoTo Handler
    d = 0
    r = 10 / d
    TestResumeRetry = "retry:" & CStr(tries) & ":" & CStr(r)
    Exit Function
Handler:
    tries = tries + 1
    d = 2
    Resume
End Function

Private Function TestResumeLabel() As String
    Dim s As String
    On Error GoTo Handler
    Err.Raise 11
    s = "skipped"
AfterErr:
    TestResumeLabel = "label:" & s & ":" & CStr(Err.Number)
    Exit Function
Handler:
    s = "handled-" & CStr(Err.Number)
    Resume AfterErr
End Function

Private Function TestGotoNeg1() As String
    Dim log As String
    On Error GoTo H1
    Err.Raise 11
    TestGotoNeg1 = "unreached"
    Exit Function
H1:
    log = "H1:" & CStr(Err.Number)
    On Error GoTo -1
    On Error GoTo H2
    Err.Raise 6
    Exit Function
H2:
    log = log & "|H2:" & CStr(Err.Number)
    TestGotoNeg1 = log
End Function

Public Function Probe() As String
    Probe = "8|" & TestResumeRetry() & "|" & TestResumeLabel() & "|" & TestGotoNeg1()
End Function
