Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim src As Variant
    Dim r1 As Variant
    Dim r2 As Variant
    Dim r3 As Variant
    Dim r4 As Variant
    src = Array("Alpha", "beta", "ALPHABET", "gamma")
    r1 = Filter(src, "alp", True, vbTextCompare)
    r2 = Filter(src, "Alp", True, vbBinaryCompare)
    r3 = Filter(src, "alp", False, vbTextCompare)
    r4 = Filter(src, "zzz")
    Probe = "8|" & Join(r1, ",") & "|" & Join(r2, ",") & "|" & Join(r3, ",") & "|" & LBound(r4) & ":" & UBound(r4) & "|" & VarType(r1)
End Function
