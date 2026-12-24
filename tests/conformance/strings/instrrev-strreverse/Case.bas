Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    s = InStrRev("abcabc", "b") & InStrRev("abcabc", "b", 4) & InStrRev("abcabc", "b", 1) & InStrRev("abcabc", "bc", 5) & InStrRev("abcabc", "bc", 6) & " "
    s = s & InStrRev("abc", "") & InStrRev("", "a") & InStrRev("", "") & InStrRev("abc", "", 2) & InStrRev("abc", "c", 5) & InStrRev("abc", "abcd") & " "
    s = s & InStrRev("aBcaxc", "b", , 1) & InStrRev("aBcaxc", "b") & InStrRev("aBcabc", "B", -1, vbTextCompare) & InStrRev("aaaa", "aa", 3) & VarType(InStrRev("a", "a")) & " "
    s = s & InStrRev(ChrW(233) & "x" & ChrW(201), ChrW(233), -1, 1) & InStrRev(ChrW(26085) & "b" & ChrW(26085), ChrW(26085), 2) & " "
    s = s & StrReverse("abc") & StrReverse(123) & StrReverse("") & StrReverse("a" & ChrW(233) & ChrW(26085)) & VarType(StrReverse("a")) & " "
    On Error Resume Next
    v = InStrRev("a", "a", 0): s = s & Failure()
    v = InStrRev("a", "a", -2): s = s & Failure()
    v = InStrRev(Null, "a"): s = s & Failure()
    v = InStrRev("a", Null): s = s & Failure()
    v = InStrRev("a", "a", 1, -1): s = s & Failure()
    v = StrReverse(Null): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
