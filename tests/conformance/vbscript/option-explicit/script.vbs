Option Explicit
Dim known
known = 1
On Error Resume Next
unknown = 5
WScript.Echo Err.Number, Err.Description
WScript.Echo Err.Source
Err.Clear
known = other + 1
WScript.Echo Err.Number, known
Err.Clear
Missing 1
WScript.Echo Err.Number
Err.Clear
known = 2
WScript.Echo Err.Number, known
