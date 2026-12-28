Option Explicit
Sub Boom()
    Err.Raise 1234, "MySrc", "MyMsg"
End Sub
Sub Middle()
    Boom
End Sub
On Error Resume Next
Middle
WScript.Echo Err.Number & "|" & Err.Source & "|" & Err.Description
Err.Clear
WScript.Echo Err.Number & "|" & Err.Description
Dim z: z = 1 / 0
WScript.Echo Err.Number
On Error GoTo 0
