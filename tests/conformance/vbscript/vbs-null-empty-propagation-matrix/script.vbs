Option Explicit
Dim e, n
n = Null
WScript.Echo IsEmpty(e) & "," & IsNull(n) & "," & IsNumeric(e) & "," & IsNumeric(n)
WScript.Echo (e + 5) & "|" & (e & "x") & "|" & (n & "x") & "|" & IsNull(n + 5) & "|" & IsNull(n = n) & "|" & IsNull(n <> 1)
WScript.Echo (False And n) & "," & IsNull(True And n) & "," & (True Or n) & "," & IsNull(False Or n) & "," & IsNull(True Xor n)
