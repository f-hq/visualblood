Option Explicit
Sub Boom()
    Dim y: y = 1 \ 0
End Sub
Sub Swallowed()
    On Error Resume Next
    Dim y: y = 1 \ 0
    WScript.Echo "in=" & Err.Number
    Err.Clear
    WScript.Echo "clr=" & Err.Number
End Sub
Swallowed
On Error Resume Next
Err.Clear
Boom
WScript.Echo "caller=" & Err.Number
Err.Clear
WScript.Echo "after=" & Err.Number
