Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As Single, s2 As Single: s1 = 1!: s2 = 2!
    Dim i1 As Integer, i2 As Integer: i1 = 1: i2 = 2
    Dim l1 As Long: l1 = 2
    Dim d1 As Double: d1 = 2#
    Dim c1 As Currency, c2 As Currency: c1 = 1@: c2 = 2@
    Probe = "8|" & VarType(s1 / s2) & "|" & VarType(s1 / i1) & "|" & VarType(s1 / l1) & "|" & VarType(s1 / d1) & "|" & VarType(c1 / c2) & "|" & VarType(i1 / i2) & "|" & VarType(s1 ^ s2)
End Function
