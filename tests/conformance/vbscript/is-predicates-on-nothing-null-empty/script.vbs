Option Explicit
Function Desc(v)
    Desc = VarType(v) & ":" & TypeName(v) & ":" & _
        IsEmpty(v) & "," & IsNull(v) & "," & IsNumeric(v) & "," & IsDate(v) & "," & IsObject(v) & "," & IsArray(v)
End Function
WScript.Echo Desc(Empty)
WScript.Echo Desc(Null)
WScript.Echo Desc(Nothing)
WScript.Echo Desc("123") & "|" & Desc(DateSerial(2024, 5, 6)) & "|" & Desc(Array(1, 2))
