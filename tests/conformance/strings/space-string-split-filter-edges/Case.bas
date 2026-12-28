Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim sp0 As String, sp4 As String, s1 As String, s2 As String
    Dim emptyArr() As String, limArr() As String
    Dim src As Variant, f1 As Variant, f2 As Variant
    sp0 = "[" & Space(0) & "]"
    sp4 = "[" & Space$(4) & "]"
    s1 = String(3, "ab")
    s2 = String$(3, 65)
    emptyArr = Split("", ",")
    limArr = Split("a,b,c", ",", 2)
    src = Array("Apple", "apricot", "Banana")
    f1 = Filter(src, "ap", True, vbTextCompare)
    f2 = Filter(src, "ap", False, vbBinaryCompare)
    Probe = "8|" & sp0 & "|" & sp4 & "|" & s1 & "|" & s2 & "|" & _
            CStr(UBound(emptyArr)) & "|" & Join(limArr, ";") & "|" & _
            Join(f1, ",") & "|" & Join(f2, ",")
End Function
