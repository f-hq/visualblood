Option Explicit
Dim a(), b(2), e1
ReDim a(3)
a(0) = 10: a(1) = 20: a(2) = 30: a(3) = 40
ReDim Preserve a(1)
WScript.Echo UBound(a) & ":" & a(0) & "," & a(1)
b(0) = "x": b(1) = "y"
Erase b
WScript.Echo IsEmpty(b(0)) & ":" & UBound(b)
Erase a
On Error Resume Next
Err.Clear
Dim u: u = UBound(a)
e1 = Err.Number
On Error GoTo 0
WScript.Echo e1 & ":" & UBound(Array())
