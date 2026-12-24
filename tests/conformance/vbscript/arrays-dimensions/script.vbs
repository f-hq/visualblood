Option Explicit
Dim a(1, 2), b(), c, i, j, k, r
Function E()
    E = "E" & Err.Number & " "
    Err.Clear
End Function
For i = 0 To 1
    For j = 0 To 2
        a(i, j) = i * 10 + j
    Next
Next
For Each k In a
    r = r & k & " "
Next
r = r & LBound(a, 2) & UBound(a, 1) & UBound(a, 2) & " "
ReDim b(1, 1)
b(1, 1) = "x"
ReDim Preserve b(1, 3)
r = r & b(1, 1) & UBound(b, 2) & " "
ReDim c(2)
c(1.5) = 4
WScript.Echo r & c(2)
On Error Resume Next
r = ""
i = a(2, 0): r = r & E
i = a(0): r = r & E
i = UBound(a, 3): r = r & E
ReDim Preserve b(2, 3): r = r & E
ReDim a(1): r = r & E
Erase b
i = UBound(b): r = r & E
ReDim c(-3): r = r & E & UBound(c)
WScript.Echo r
