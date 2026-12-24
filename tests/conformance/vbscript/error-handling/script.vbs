Sub Unhandled()
    Dim q
    q = 1 / 0
    WScript.Echo "never"
End Sub
Sub Handled()
    On Error Resume Next
    Dim q
    q = 1 / 0
    WScript.Echo "handled", Err.Number
End Sub
Handled
WScript.Echo "after", Err.Number
On Error Resume Next
Unhandled
WScript.Echo Err.Number, Err.Description, Err.Source
Err.Clear
WScript.Echo Err.Number, "[" & Err.Description & "]"
Dim x
x = 0 / 0
WScript.Echo Err.Number
Err.Raise 1000, "me", "mine"
Err.Raise 1001
WScript.Echo Err.Number, Err.Description, Err.Source
Err.Clear
Err.Raise 1001
WScript.Echo Err.Number, Err.Description, Err.Source
If Err Then WScript.Echo "set"
If "x" Then
    WScript.Echo "body runs"
End If
On Error GoTo 0
WScript.Echo Err.Number
