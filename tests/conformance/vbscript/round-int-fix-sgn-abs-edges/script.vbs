Option Explicit
WScript.Echo Round(0.5) & "," & Round(1.5) & "," & Round(2.5) & "," & Round(1.25, 1) & "," & Round(1.35, 1)
WScript.Echo Int(-2.1) & "," & Fix(-2.1) & "," & Int(2.9) & "," & Fix(2.9)
WScript.Echo Sgn(-0.1) & "," & Sgn(0) & "," & Sgn(9) & "|" & Abs(-32768) & ":" & VarType(Abs(-32768))
