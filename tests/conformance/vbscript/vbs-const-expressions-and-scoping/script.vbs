Option Explicit
Const G_A = 10
Private Const G_B = &H10
Public Const G_C = "ok"
Function TestLocal()
    Const G_A = 99
    TestLocal = G_A & "|" & G_B & "|" & G_C
End Function
WScript.Echo G_A & "|" & TestLocal() & "|" & Len(vbCrLf) & "|" & Len(vbTab) & "|" & Len(vbNullString)
