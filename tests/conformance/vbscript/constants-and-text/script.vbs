Const LIMIT = 5, NAME = "x"
Const LOW = -3
Sub Inner()
    Const LIMIT = 2
    WScript.Echo LIMIT
End Sub
Inner
WScript.Echo LIMIT, NAME, LOW, vbObjectError, vbTrue
WScript.Echo Left("hello", 2) & Mid("hello", 2, 3) & Right("hello", 2), UCase("aB"), LCase("aB"), Len("")
WScript.Echo InStr("hello", "l"), InStr(4, "hello", "l"), InStr("a", "z"), Replace("aXbX", "X", "-"), "[" & Trim(" a ") & Space(2) & "]"
On Error Resume Next
LIMIT = 6
WScript.Echo Err.Number, Err.Description, LIMIT
