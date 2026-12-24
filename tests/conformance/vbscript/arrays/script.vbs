Dim fixed(2), grown(), item, s
fixed(0) = 1
fixed(1) = "b"
fixed(2) = 2.5
For Each item In fixed
    s = s & item & ","
Next
WScript.Echo s, TypeName(item), LBound(fixed), UBound(fixed)
WScript.Echo TypeName(fixed), VarType(fixed), IsArray(fixed), IsArray(s)
ReDim grown(1)
grown(1) = "kept"
ReDim Preserve grown(3)
WScript.Echo grown(1), UBound(grown), TypeName(grown(3))
Dim plain
ReDim plain(4)
plain(4) = 9
WScript.Echo plain(4), UBound(plain)
On Error Resume Next
fixed(3) = 1
WScript.Echo Err.Number, Err.Description
Err.Clear
ReDim fixed(5)
WScript.Echo Err.Number, UBound(fixed)
Err.Clear
Dim none()
s = UBound(none)
WScript.Echo Err.Number
Err.Clear
For Each item In 5
    WScript.Echo "body"
Next
WScript.Echo Err.Number, Err.Description
