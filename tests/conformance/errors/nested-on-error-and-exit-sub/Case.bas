Attribute VB_Name = "Case"
Option Explicit

Private Sub InnerBoom()
    Err.Raise 42, "Inner", "boom"
End Sub

Private Function CatchAndExit() As String
    On Error GoTo H
    InnerBoom
    CatchAndExit = "never"
    Exit Function
H:
    CatchAndExit = Err.Number & ":" & Err.Source
    Exit Function
End Function

Private Function ResetAndCatchTwice() As String
    Dim s As String
    On Error GoTo H1
    Err.Raise 11
    Exit Function
H1:
    s = "h1=" & Err.Number
    On Error GoTo -1
    On Error GoTo H2
    Err.Raise 13
    Exit Function
H2:
    ResetAndCatchTwice = s & ",h2=" & Err.Number
End Function

Public Function Probe() As String
    Dim a As String, b As String
    a = CatchAndExit()
    Dim afterExitErr As Long
    afterExitErr = Err.Number
    b = ResetAndCatchTwice()
    Probe = "8|" & a & "|after=" & afterExitErr & "|" & b
End Function
