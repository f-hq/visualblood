Const TEXT = "5"
Dim n, s, e, t
n = 5
s = "5"
t = True
WScript.Echo n = s, n = "5", s = 5, "5" = 5, n < "10", (n + 0) = "5", CInt(5) = s
WScript.Echo n = TEXT, "a" < "B", e = "", e = 0, True = "True", t = "-1", t = -1
On Error Resume Next
s = "x"
WScript.Echo n < s, s < n
WScript.Echo s = 5
WScript.Echo Err.Number
If Null Then WScript.Echo "yes" Else WScript.Echo "no"
Select Case "5"
Case 5
    WScript.Echo "number"
Case Else
    WScript.Echo "else"
End Select
