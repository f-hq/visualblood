Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim src As Variant: src = Array("Apple", "banana", "APRICOT", "cherry")
    Dim f1 As Variant: f1 = Filter(src, "ap", True, vbTextCompare)
    Dim f2 As Variant: f2 = Filter(src, "ap", False, vbTextCompare)
    Dim f3 As Variant: f3 = Filter(src, "Ap", True, vbBinaryCompare)
    Dim f4 As Variant: f4 = Filter(src, "zzz", True, vbTextCompare)
    Dim sp0 As Variant: sp0 = Split("", ",")
    Dim sp1 As Variant: sp1 = Split("a,b,c,d", ",", 2)
    Dim sp2 As Variant: sp2 = Split("a,b", ",", 0)
    Dim sp3 As Variant: sp3 = Split("ab", "")
    Probe = "8|" & Join(f1, ";") & "|" & Join(f2, ";") & "|" & Join(f3, ";") & "|" & _
        CStr(UBound(f4)) & "|" & CStr(UBound(sp0)) & "|" & Join(sp1, "/") & "|" & _
        CStr(UBound(sp2)) & "|" & Join(sp3, "/")
End Function
