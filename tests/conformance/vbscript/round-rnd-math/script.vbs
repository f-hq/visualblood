Dim i, r, v
Function E()
    E = "E" & Err.Number & " "
    Err.Clear
End Function
WScript.Echo Round(2.5) & Round(3.5) & Round(-2.5) & " " & Round(2.675, 2) & " " & Round(1.005, 2) & " " & VarType(Round(5)) & VarType(Round(5.5)) & " " & Round(CSng(2.55), 1)
WScript.Echo Rnd & " " & Rnd() & " " & Rnd(0)
Rnd -1
For i = 1 To 3
    r = r & Rnd & " "
Next
Rnd -1
Randomize 42
WScript.Echo r & Rnd & " " & Rnd(-2) & " " & VarType(Rnd) & " " & Int(Rnd * 6) + 1
Rnd -1
r = Rnd - Rnd
WScript.Echo r
WScript.Echo Sin(1) & " " & Cos(1) & " " & Tan(1) & " " & Atn(1) & " " & Log(10) & " " & Exp(1) & " " & CSng(1 / 3)
On Error Resume Next
r = ""
v = Round(1.5, -1): r = r & E
v = Log(0): r = r & E
v = Exp(710): r = r & E
v = Rnd("a"): r = r & E
v = Sin(Null): r = r & E
WScript.Echo r
