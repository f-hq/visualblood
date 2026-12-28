Option Explicit
WScript.Echo (Not CByte(0)) & ":" & VarType(Not CByte(0)) & "|" & (Not CByte(5)) & ":" & VarType(Not CByte(5))
WScript.Echo (Not 0) & "|" & (Not -1) & "|" & (12 Eqv 10) & "|" & (12 Xor 10)
WScript.Echo (True Imp False) & "|" & (False Imp Null) & "|" & (Null Imp True) & "|" & IsNull(True Imp Null)
