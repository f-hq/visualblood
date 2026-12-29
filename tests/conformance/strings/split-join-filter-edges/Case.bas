Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a0() As String: a0 = Split("", ",")
    Dim a1() As String: a1 = Split("a,b,c,d", ",", 2)
    Dim a2() As String: a2 = Split("a,b,c", ",", 0)
    Dim src As Variant: src = Array("Apple", "banana", "APRICOT", "cherry")
    Dim f1() As String: f1 = Filter(src, "ap", True, vbTextCompare)
    Dim f2() As String: f2 = Filter(src, "ap", False, vbTextCompare)
    Probe = "8|" & UBound(a0) & "|" & UBound(a1) & ":" & Join(a1, ";") & "|" & UBound(a2) & "|" & Join(f1, ",") & "|" & Join(f2, ",") & "|" & Join(a0, ",")
End Function
