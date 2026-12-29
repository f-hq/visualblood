Option Explicit
WScript.Echo (12 And 10) & "," & (12 Or 10) & "," & (12 Xor 10) & "," & (Not 0) & "," & (5 Eqv 3) & "," & (5 Imp 3)
WScript.Echo (False And Null) & "," & (True Or Null) & "," & IsNull(True And Null) & "," & IsNull(False Or Null)
WScript.Echo ((1 < 2) And (3 = 3)) & "," & ((2 = 3) Or (4 > 1))
