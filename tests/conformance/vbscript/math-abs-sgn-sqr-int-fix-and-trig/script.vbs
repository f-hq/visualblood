Option Explicit
WScript.Echo Abs(-42) & "," & Sgn(-5) & "," & Sgn(0) & "," & Sgn(9) & "," & Sqr(81)
WScript.Echo Int(-2.1) & "," & Fix(-2.1) & "," & Round(2.5) & "," & Round(3.5)
WScript.Echo Round(Sin(0), 6) & "," & Round(Cos(0), 6) & "," & Round(Tan(0), 6) & "," & Round(Atn(1) * 4, 6)
WScript.Echo Round(Exp(1), 6) & "," & Round(Log(Exp(2)), 6)
