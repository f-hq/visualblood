Option Explicit
WScript.Echo Abs(-7) & "," & Sgn(-5) & "," & Sgn(0) & "," & Sgn(9)
WScript.Echo Int(-2.3) & "," & Fix(-2.3) & "," & Round(2.5) & "," & Round(3.5) & "," & Round(1.235, 2)
WScript.Echo Sqr(81) & "," & Round(Exp(1), 6) & "," & Round(Log(Exp(2)), 6) & "," & Round(Atn(1) * 4, 6)
WScript.Echo CBool(1) & "," & CByte(200) & "," & CInt(3.5) & "," & CLng(-4.5) & "," & CCur(1.25)
