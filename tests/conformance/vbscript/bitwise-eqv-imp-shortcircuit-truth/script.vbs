Option Explicit
WScript.Echo (True Eqv True) & "," & (True Eqv False) & "," & (False Eqv False)
WScript.Echo (True Imp True) & "," & (True Imp False) & "," & (False Imp True) & "," & (False Imp False)
WScript.Echo (False Imp Null) & "," & (Null Imp True) & "," & IsNull(True Imp Null)
WScript.Echo (12 And 10) & "," & (12 Or 10) & "," & (12 Xor 10) & "," & (Not 0) & "," & (Not -1)
