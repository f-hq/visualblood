Option Explicit
Dim a(), f(2)
ReDim a(1, 2)
a(0, 0) = 10: a(0, 1) = 11: a(0, 2) = 12
a(1, 0) = 20: a(1, 1) = 21: a(1, 2) = 22
ReDim Preserve a(1, 3)
a(1, 3) = 23
WScript.Echo UBound(a, 1) & "," & UBound(a, 2) & "|" & a(0, 0) & "," & a(1, 2) & "," & IsEmpty(a(0, 3)) & "," & a(1, 3)
ReDim Preserve a(1, 1)
WScript.Echo UBound(a, 2) & "|" & a(0, 1) & "," & a(1, 1)
Erase a
On Error Resume Next
Dim u: u = UBound(a)
WScript.Echo IsArray(a) & "|err=" & Err.Number & ",u=" & u
Err.Clear
On Error GoTo 0
f(0) = 7: f(1) = "hi": Erase f
WScript.Echo UBound(f) & "|" & IsEmpty(f(0)) & "," & IsEmpty(f(1))
