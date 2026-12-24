Dim r, v
Function E()
    E = "E" & Err.Number & " "
    Err.Clear
End Function
WScript.Echo StrReverse("abc") & StrReverse(123) & StrReverse("")
WScript.Echo InStrRev("abcabc", "b") & InStrRev("abcabc", "b", 4) & InStrRev("abcabc", "bc", 5) & InStrRev("abc", "") & InStrRev("", "a") & InStrRev("abc", "c", 5) & InStrRev("aBcabc", "B", -1, 1)
WScript.Echo InStr(1, "abCd", "c", 1) & InStr(1, "abCd", "c", 0) & InStr(2, "CxCx", "c", 1) & InStr(1, "a", "A", 1033)
On Error Resume Next
v = StrReverse(Null): r = r & E
v = InStrRev("a", "a", 0): r = r & E
v = InStrRev(Null, "a"): r = r & E
v = InStrRev("a", "a", , 1): r = r & E
v = InStr(1, "a", "a", 2): r = r & E
v = InStr(1, "a", "a", 99999): r = r & E
v = InStrRev("a", "a", -1, 2): r = r & E
WScript.Echo r
