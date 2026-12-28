Option Explicit
Dim u, n, arr, o
n = Null
arr = Array(1, 2)
Set o = Nothing
WScript.Echo IsEmpty(u) & "," & IsEmpty(0) & "," & IsNull(n) & "," & IsNull(u)
WScript.Echo IsArray(arr) & "," & IsArray(123) & "," & IsObject(o) & "," & IsObject(arr)
WScript.Echo IsNumeric("42.5") & "," & IsNumeric("abc") & "," & IsNumeric(True) & "," & IsDate("2024-02-29") & "," & IsDate("not-a-date")
