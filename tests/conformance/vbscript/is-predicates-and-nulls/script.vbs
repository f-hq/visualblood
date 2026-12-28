Option Explicit
Dim e, o, a
Set o = Nothing
a = Array(10, 20)
WScript.Echo IsEmpty(e) & "|" & IsNull(Null) & "|" & IsNumeric("42.5") & "|" & IsNumeric("abc")
WScript.Echo IsDate("2024-01-15") & "|" & IsArray(a) & "|" & IsObject(o)
WScript.Echo IsNull(Null + 1) & "|" & IsNull(Null * 0) & "|" & (Null & "hi")
WScript.Echo (False And Null) & "|" & (True Or Null) & "|" & IsNull(True And Null) & "|" & IsNull(Not Null)
