Attribute VB_Name = "Case"
Option Explicit

Private Function Test(ByVal text As String, ByVal pattern As String) As String
    On Error GoTo Failed
    Test = IIf(text Like pattern, "1", "0")
    Exit Function
Failed:
    Test = "E" & CStr(Err.Number)
End Function

Public Function Probe() As String
    Dim s As String
    Dim p As Variant
    Dim t As Variant
    For Each p In Array("a*", "*b", "a?c", "a#c", "[a-c]*", "[!a-c]*", "*[[]*", "a[*]c", "", "[]a", "[a-", "??", "a[b-b]c", "[a-cx-z]?", "[-a]*", "[!]", "[!!]", "*a*b*c*", "[z-a]", "[a]]", "[a-c-e]", "*[")
        s = s & "|"
        For Each t In Array("abc", "a*c", "a1c", "[x", "", "a", "-", "!", "xb", "ABC", "a]")
            s = s & Test(CStr(t), CStr(p))
        Next t
    Next p
    s = s & "|" & CStr("Hello World" Like "H*o W?r*") & CStr(ChrW(233) Like "[" & ChrW(224) & "-" & ChrW(246) & "]") & CStr(ChrW(233) Like "[a-z]") & CStr(123 Like "###")
    s = s & CStr(IsNull("a" Like Null)) & CStr(Not "a" Like "b") & CStr("a" & "b" Like "ab") & CStr("a" Like "a" = True) & VarType("a" Like "a")
    s = s & Test("a" & vbLf & "b", "a?b") & Test(ChrW(&HD83D) & ChrW(&HDE00), "??") & Test(ChrW(&HD83D) & ChrW(&HDE00), "?")
    Probe = CStr(VarType(s)) & "|" & s
End Function
