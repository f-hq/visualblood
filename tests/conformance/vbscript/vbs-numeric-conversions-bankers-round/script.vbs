Option Explicit
Dim b, i1, i2, l, s, d, c, bl
b = CByte(2.5)
i1 = CInt(2.5): i2 = CInt(3.5)
l = CLng(-3.5)
s = CSng(1.25)
d = CDbl("3.5")
c = CCur(12.3456)
bl = CBool(-5)
WScript.Echo b & ":" & VarType(b) & "|" & i1 & "," & i2 & ":" & VarType(i1) & "|" & l & ":" & VarType(l) & "|" & s & ":" & VarType(s) & "|" & d & ":" & VarType(d) & "|" & c & ":" & VarType(c) & "|" & bl & ":" & VarType(bl)
