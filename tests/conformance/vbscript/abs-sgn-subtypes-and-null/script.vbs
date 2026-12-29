Option Explicit
Dim a1, a2, a3, a4, a5, a6, aNull, s1, s2, eSgn
a1 = Abs(CByte(5))
a2 = Abs(CInt(-5))
a3 = Abs(CLng(-5))
a4 = Abs(CSng(-1.5))
a5 = Abs(CCur("-2.25"))
a6 = Abs("-4.5")
aNull = Abs(Null)
s1 = Sgn(CCur("-2.25"))
s2 = Sgn(0)
On Error Resume Next
Dim dummy: dummy = Sgn(Null)
eSgn = Err.Number: Err.Clear
On Error GoTo 0
WScript.Echo VarType(a1) & "," & VarType(a2) & "," & VarType(a3) & "," & VarType(a4) & "," & VarType(a5) & "," & VarType(a6) & ":" & a6 & "|null=" & IsNull(aNull)
WScript.Echo VarType(s1) & ":" & s1 & "," & VarType(s2) & ":" & s2 & "|e=" & eSgn
