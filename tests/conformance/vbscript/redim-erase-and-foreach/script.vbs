Option Explicit
Dim dyn()
ReDim dyn(2)
dyn(0) = "a": dyn(1) = "b": dyn(2) = "c"
ReDim Preserve dyn(4)
dyn(3) = "d": dyn(4) = "e"
Dim s, x
For Each x In dyn
    s = s & x
Next
WScript.Echo s & "|" & LBound(dyn) & ":" & UBound(dyn) & "|" & IsArray(dyn)
Erase dyn
On Error Resume Next
Dim ub
ub = UBound(dyn)
WScript.Echo "erased:" & Err.Number
Err.Clear
Dim fixArr(2)
fixArr(0) = 10: fixArr(1) = 20
Erase fixArr
WScript.Echo "fix:" & IsEmpty(fixArr(0)) & ":" & UBound(fixArr)
