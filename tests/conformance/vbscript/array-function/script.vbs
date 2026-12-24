Option Explicit
Dim v, w, k, r, f(2), d()
Function E()
    E = "E" & Err.Number & " "
    Err.Clear
End Function
v = Array(1, "a", 2.5, Array(7, 8))
r = LBound(v) & UBound(v) & VarType(v) & TypeName(v) & v(1) & v(3)(1) & UBound(Array()) & Array(4, 5)(1) & " "
v(3)(1) = 9
w = v
w(0) = 5
r = r & v(3)(1) & v(0) & w(0) & " "
For Each k In v
    If Not IsArray(k) Then r = r & k & "-"
Next
WScript.Echo r
On Error Resume Next
r = ""
For Each k In v
    v = 5
    r = r & E
Next
r = r & VarType(v) & " "
f = Array(1): r = r & E
d = Array(1): r = r & E
v = f: v(1) = 3: r = r & E & v(1) & f(1)
Erase v: r = r & E & IsArray(v): r = r & UBound(v): r = r & E
Array = 5: r = r & E
WScript.Echo r
