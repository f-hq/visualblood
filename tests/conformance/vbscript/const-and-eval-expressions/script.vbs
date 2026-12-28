Option Explicit
Const A = 10
Const B = &H10
Const MSG = "ok"
WScript.Echo A & "|" & B & "|" & MSG
WScript.Echo (2 + 3 * 4) & "|" & (2 ^ 3) & "|" & (-2 ^ 2) & "|" & (17 \ 5) & "|" & (17 Mod 5)
WScript.Echo (True Eqv False) & "|" & (False Imp True) & "|" & (True Xor False)
