Option Explicit
Sub Boom()
    Err.Raise vbObjectError + 42, "MySrc", "MyDesc"
End Sub

Sub Swallowed()
    On Error Resume Next
    Dim x
    x = 1 / 0
    WScript.Echo "inner=" & Err.Number
    Err.Clear
    WScript.Echo "cleared=" & Err.Number
End Sub

Swallowed
On Error Resume Next
Boom
WScript.Echo "outer=" & (Err.Number - vbObjectError) & "|" & Err.Source & "|" & Err.Description
Err.Clear
On Error GoTo 0
WScript.Echo "after=" & Err.Number
