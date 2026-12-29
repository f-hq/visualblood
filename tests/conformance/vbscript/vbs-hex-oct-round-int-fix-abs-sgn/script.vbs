Option Explicit
WScript.Echo Hex(0.5) & "|" & Hex(1.5) & "|" & Hex(2.5) & "|" & Hex(-1) & "|" & Hex(CLng(-1)) & "|" & Oct(-1) & "|" & Oct(CLng(-1))
WScript.Echo Round(2.5) & "|" & Round(3.5) & "|" & Round(-2.5) & "|" & Round(1.235, 2) & "|" & Round(1.245, 2)
WScript.Echo Int(-2.3) & "|" & Fix(-2.3) & "|" & Abs(-7.5) & "|" & Sgn(-5) & "|" & Sgn(0) & "|" & Sgn(5)
