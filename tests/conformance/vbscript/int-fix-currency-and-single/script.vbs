Option Explicit
Dim ic, fc, isg, fsg
ic = Int(CCur("-1.5"))
fc = Fix(CCur("-1.5"))
isg = Int(CSng("-1.5"))
fsg = Fix(CSng("-1.5"))
WScript.Echo VarType(ic) & ":" & ic & "|" & VarType(fc) & ":" & fc & "|" & VarType(isg) & ":" & isg & "|" & VarType(fsg) & ":" & fsg
