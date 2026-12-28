Option Explicit
Sub Boom()
    Err.Raise 513, "MySrc", "MyDesc"
End Sub
On Error Resume Next
Dim x
x = 1 / 0
WScript.Echo Err.Number
Err.Clear
WScript.Echo Err.Number
Boom
WScript.Echo Err.Number & "|" & Err.Source & "|" & Err.Description
Err.Clear
On Error Goto 0
WScript.Echo "done"
