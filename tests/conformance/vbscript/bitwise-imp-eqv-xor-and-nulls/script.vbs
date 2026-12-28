Option Explicit
WScript.Echo (True Imp True) & "," & (True Imp False) & "," & (False Imp True) & "," & (False Imp False)
WScript.Echo (True Eqv True) & "," & (True Eqv False) & "," & (False Eqv False)
WScript.Echo (True Xor True) & "," & (True Xor False) & "," & (6 Xor 3) & "," & (6 Imp 3) & "," & (6 Eqv 3)
WScript.Echo IsNull(True And Null) & "," & (False And Null) & "," & (True Or Null) & "," & IsNull(False Or Null)
WScript.Echo (False Imp Null) & "," & IsNull(True Imp Null) & "," & (Null Imp True) & "," & IsNull(Null Eqv True)
