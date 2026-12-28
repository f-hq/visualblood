Option Explicit
Dim a(), b()
ReDim a(1, 1)
a(0, 0) = 1: a(0, 1) = 2: a(1, 0) = 3: a(1, 1) = 4
ReDim Preserve a(1, 2)
a(0, 2) = 5: a(1, 2) = 6
ReDim Preserve a(1, 0)
WScript.Echo UBound(a, 1) & "," & UBound(a, 2) & ":" & a(0, 0) & "," & a(1, 0)
ReDim b(2)
b(0) = "x": b(1) = "y"
ReDim Preserve b(0)
WScript.Echo UBound(b) & ":" & b(0)
Erase b
On Error Resume Next
Err.Clear
Dim u
u = UBound(b)
WScript.Echo "err=" & Err.Number
