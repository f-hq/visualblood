Option Explicit
Dim hits
hits = 0
Function Probe(v)
    hits = hits + 1
    Probe = v
End Function
Dim r1, r2
r1 = Probe(False) And Probe(True)
r2 = Probe(True) Or Probe(False)
WScript.Echo r1 & "," & r2 & "|hits=" & hits
WScript.Echo IsNull(True And Null) & "," & (False And Null) & "," & (True Or Null) & "," & IsNull(False Or Null)
