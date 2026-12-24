Attribute VB_Name = "Case"
Option Explicit

Private Function Restart() As Double
    Dim v As Single
    v = Rnd(-1)
End Function

Public Function Probe() As String
    Dim s As String
    Dim d As Double
    Dim n As Long
    Call Restart: d = Rnd() - Rnd(): s = d & " "
    Call Restart: d = Rnd + Rnd + Rnd * 2: s = s & d & " "
    Call Restart: d = Sqr(-2 * Log(Rnd)) * Cos(6.28 * Rnd): s = s & d & " "
    Call Restart: d = Int(Rnd * 10) + Int(Rnd * 100): s = s & d & " "
    Call Restart: s = s & Int(Rnd * 10) & Int(Rnd * 100) & " "
    Call Restart: s = s & CStr(Rnd < Rnd) & CStr(Rnd = Rnd(0)) & " "
    Call Restart
    For n = 1 To 5
        If Rnd * Rnd < Rnd Then s = s & "a" Else s = s & "b"
    Next n
    Probe = CStr(VarType(s)) & "|" & s
End Function
