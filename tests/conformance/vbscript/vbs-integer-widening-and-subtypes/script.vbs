Option Explicit
Dim a, b, c
a = 32767 + 1
b = -32768 - 1
c = 2147483647 + 1
WScript.Echo VarType(1 + 1) & ":" & (1 + 1) & "|" & VarType(a) & ":" & a & "|" & VarType(b) & ":" & b & "|" & VarType(c) & ":" & c
WScript.Echo VarType(CByte(5)) & "|" & VarType(CInt(5)) & "|" & VarType(CLng(5)) & "|" & VarType(CSng(5)) & "|" & VarType(CDbl(5)) & "|" & VarType(CCur(5)) & "|" & VarType(CBool(1))
