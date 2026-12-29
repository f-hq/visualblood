Option Explicit
Dim e1, s1, d1, e2, e3
On Error Resume Next
Err.Raise 1001, "MySrc", "MyDesc"
e1 = Err.Number: s1 = Err.Source: d1 = Err.Description
Err.Clear
e2 = Err.Number
Err.Raise 1002
On Error GoTo 0
e3 = Err.Number
WScript.Echo e1 & "|" & s1 & "|" & d1 & "|" & e2 & "|" & e3
