On Error Resume Next
Sub Try(name)
    WScript.Echo name, Err.Number, Err.Description, VarType(result)
    Err.Clear
End Sub
result = CVar(1)
Try "CVar"
result = CVErr(5)
Try "CVErr"
result = IsError(1)
Try "IsError"
result = Str(5)
Try "Str"
result = IIf(True, 1, 2)
Try "IIf"
result = Format(1)
Try "Format"
result = CLngLng(1)
Try "CLngLng"
Call CVar(1)
Try "Call"
MkDir "x"
Try "MkDir"
result = VBA.CStr(1)
Try "VBA"
result = IsError
Try "without arguments"
WScript.Echo VarType(vbKeyA), VarType(vbBack), VarType(vbLongLong), VarType(vbUpperCase)
CVErr = "free"
Format = 3
Dim Val
Val = 4
WScript.Echo CVErr, Format, Val, Err.Number
