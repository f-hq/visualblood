Option Explicit
On Error Resume Next
Err.Raise 1234, "MySrc", "boom"
WScript.Echo Err.Number & "|" & Err.Source & "|" & Err.Description
Err.Clear
WScript.Echo Err.Number & "|[" & Err.Source & "]|[" & Err.Description & "]"
Dim x: x = 1 / 0
WScript.Echo Err.Number
On Error GoTo 0
WScript.Echo Err.Number
