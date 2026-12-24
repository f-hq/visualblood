Sub AddOne(n)
    n = n + 1
End Sub
Sub Keep(ByVal n)
    n = 99
End Sub
Function Double2(n)
    n = n * 2
    Double2 = n
End Function
Function Sum(n)
    If n = 0 Then Sum = 0 Else Sum = n + Sum(n - 1)
End Function
Function Nothing2()
End Function
Dim v
v = 1
AddOne v
AddOne(v)
Call AddOne(v)
Call AddOne((v))
WScript.Echo v
Keep v
WScript.Echo v, Double2(v), v, Double2((v)), v
WScript.Echo Sum(10), TypeName(Nothing2()), TypeName(Nothing2)
On Error Resume Next
AddOne
WScript.Echo Err.Number, Err.Description
Err.Clear
v = AddOne(v)
WScript.Echo Err.Number
Err.Clear
NoSuchSub 1
WScript.Echo Err.Number, Err.Description
