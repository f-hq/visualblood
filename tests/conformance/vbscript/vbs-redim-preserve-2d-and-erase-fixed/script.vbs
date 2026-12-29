Option Explicit
Dim f(2)
f(0) = 10: f(1) = 20: f(2) = 30
Erase f
Dim d()
ReDim d(1, 1)
d(0, 0) = "A": d(1, 0) = "B": d(0, 1) = "C": d(1, 1) = "D"
ReDim Preserve d(1, 2)
d(1, 2) = "Z"
Dim kept
kept = d(0, 0) & d(1, 0) & d(0, 1) & d(1, 1) & d(1, 2) & ":" & UBound(d, 2)
Erase d
Dim errU, tmp
On Error Resume Next
Err.Clear
tmp = UBound(d, 1)
errU = Err.Number
On Error GoTo 0
WScript.Echo IsEmpty(f(1)) & "," & UBound(f) & "|" & kept & "|" & errU
