Option Explicit
Dim p, q, f1, f2
p = Split("a,b,c,d", ",", 3)
WScript.Echo UBound(p) & "|" & p(0) & "|" & p(1) & "|" & p(2)
q = Split("OneXTwoxThree", "x", -1, vbTextCompare)
WScript.Echo Join(q, "-")
f1 = Filter(Array("Apple", "apricot", "Banana"), "ap", True, vbTextCompare)
f2 = Filter(Array("Apple", "apricot", "Banana"), "ap", False, vbTextCompare)
WScript.Echo Join(f1, ",") & "|" & Join(f2, ",")
WScript.Echo Replace("aBaBa", "b", "X", 1, 1, vbTextCompare) & "|" & Replace("aBaBa", "b", "X", 3, -1, vbTextCompare)
