Option Explicit
Function Show(v)
    If IsNull(v) Then Show = "NULL" Else Show = CStr(v)
End Function
WScript.Echo Show(True Eqv True) & "|" & Show(True Eqv False) & "|" & Show(False Eqv False) & "|" & Show(True Imp False) & "|" & Show(False Imp True) & "|" & Show(False Imp False)
WScript.Echo Show(True Or Null) & "|" & Show(False Or Null) & "|" & Show(True And Null) & "|" & Show(False And Null) & "|" & Show(False Imp Null) & "|" & Show(Null Imp True) & "|" & Show(Null Eqv Null)
WScript.Echo (5 And 3) & "|" & (5 Or 2) & "|" & (5 Xor 3) & "|" & (Not 0)
