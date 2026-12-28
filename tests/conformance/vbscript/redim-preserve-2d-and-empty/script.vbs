Option Explicit
Dim d()
ReDim d(1, 1)
d(0, 0) = "A": d(1, 0) = "B": d(0, 1) = "C": d(1, 1) = "D"
ReDim Preserve d(1, 2)
d(0, 2) = "E": d(1, 2) = "F"
WScript.Echo IsArray(d) & "|" & UBound(d, 1) & "x" & UBound(d, 2) & "|" & d(0, 0) & d(1, 1) & d(1, 2)
ReDim Preserve d(1, 0)
WScript.Echo UBound(d, 2) & "|" & d(0, 0) & d(1, 0)
Erase d
Dim errU
On Error Resume Next
Dim u: u = UBound(d)
errU = Err.Number
On Error GoTo 0
WScript.Echo "erased=" & errU
Dim f(2)
f(1) = 42
Erase f
WScript.Echo "fixed=" & UBound(f) & ":" & IsEmpty(f(1))
