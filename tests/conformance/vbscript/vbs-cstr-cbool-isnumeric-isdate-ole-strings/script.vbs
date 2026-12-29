Option Explicit
WScript.Echo IsNumeric("$12.50") & "|" & IsNumeric("(5)") & "|" & IsNumeric("1,234") & "|" & IsNumeric("12-") & "|" & IsNumeric("&HFF") & "|" & IsNumeric("") & "|" & IsNumeric(Empty)
WScript.Echo IsDate("2024-02-29") & "|" & IsDate("2023-02-29") & "|" & IsDate("Jan 2, 2024") & "|" & IsDate("14:30") & "|" & IsDate(Empty) & "|" & IsDate(Null)
WScript.Echo CBool("True") & "|" & CBool("False") & "|" & CStr(True) & "|[" & CStr(Empty) & "]"
