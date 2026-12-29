Attribute VB_Name = "Case"
Option Explicit
DefBool A
DefByte B
DefInt C
DefLng D
DefCur E
DefSng F
DefDbl G
DefDate H
DefStr I

Public Function Probe() As String
    Dim a1, b1, c1, d1, e1, f1, g1, h1, i1, cText$
    Probe = "8|" & VarType(a1) & "|" & VarType(b1) & "|" & VarType(c1) & "|" & VarType(d1) & "|" & VarType(e1) & "|" & VarType(f1) & "|" & VarType(g1) & "|" & VarType(h1) & "|" & VarType(i1) & "|" & VarType(cText$)
End Function
