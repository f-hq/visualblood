Option Explicit
WScript.Echo IsNumeric(5) & " " & IsNumeric("42") & " " & IsNumeric("&H10") & " " & IsNumeric("abc") & " " & IsNumeric(Empty) & " " & IsNumeric(Null) & " " & IsNumeric(True) & " " & IsNumeric(CDate("2020-01-01"))
WScript.Echo VarType(Hex(10)) & " " & Hex(0) & " " & Hex(255) & " " & Hex(CByte(15)) & " " & Hex(-1) & " " & Hex(CLng(-1)) & " " & Hex(16.6) & " " & Hex(Empty) & " " & IsNull(Hex(Null))
WScript.Echo VarType(StrComp("a", "b")) & " " & StrComp("a", "A", 0) & " " & StrComp("a", "A", 1) & " " & StrComp("b", "a") & " " & IsNull(StrComp(Null, "a"))
