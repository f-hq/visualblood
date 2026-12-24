Attribute VB_Name = "Case"
Option Explicit

Private Const WHOLE = 5
Private Const THIRD As Double = 1 / 3
Private Const TEXT As String = "a" & "b" & WHOLE
Private Const PRODUCT = WHOLE * 2.5
Private Const HEXA = &HFFFF
Private Const TEST = 3 > 2
Private Const BIG = 100000
Private Const ROUNDED As Integer = 2.5
Private Const FLAG As Boolean = 7
Private Const MIXED = 7 \ 2 + 2 ^ 3
Private Const NEGATIVE = -WHOLE Mod 3

Private Function Show(ByVal v As Variant) As String
    Show = CStr(VarType(v)) & ":" & CStr(v) & " "
End Function

Public Function Probe() As String
    Dim s As String
    s = Show(WHOLE) & Show(THIRD) & Show(TEXT) & Show(PRODUCT) & Show(HEXA) & Show(TEST)
    s = s & Show(BIG) & Show(ROUNDED) & Show(FLAG) & Show(MIXED) & Show(NEGATIVE)
    Probe = CStr(VarType(s)) & "|" & s
End Function
