Option Explicit
Dim total
Function Str(x)
    Str = "own " & x
End Function
Function CVar(x)
    CVar = x * 2
End Function
Class Box
    Public CVErr
    Public Function IsError()
        IsError = "member"
    End Function
End Class
Dim b
Set b = New Box
b.CVErr = 7
WScript.Echo Str(1), CVar(4), b.CVErr, b.IsError()
On Error Resume Next
total = CVErr(1)
WScript.Echo Err.Number, Err.Description, VarType(total)
Err.Clear
Kill "x"
WScript.Echo Err.Number, Err.Description
