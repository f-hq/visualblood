Option Explicit
WScript.Echo (-7 \ 2) & "," & (-7 Mod 2) & "," & (7 Mod -2) & "," & (2.5 \ 1) & "," & (3.5 \ 1)
WScript.Echo ((-2) ^ 3) & "," & (-2 ^ 2) & "," & (0 ^ 0)
On Error Resume Next
Err.Clear
Dim z: z = 1 \ 0
WScript.Echo Err.Number
