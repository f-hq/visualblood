Option Explicit
WScript.Echo CInt(2.5) & "," & CInt(3.5) & "," & CLng(-2.5) & "," & CLng(-3.5)
WScript.Echo VarType(CByte(255)) & ":" & CByte(255) & "|" & VarType(CBool(-5)) & ":" & CBool(-5)
WScript.Echo VarType(CSng(1.5)) & ":" & CSng(1.5) & "|" & VarType(CDbl(2.5)) & ":" & CDbl(2.5) & "|" & VarType(CCur(1.23456)) & ":" & CCur(1.23456)
