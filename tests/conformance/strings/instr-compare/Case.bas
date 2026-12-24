Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim t As String
    Dim v As Variant
    t = "aAbBaA"
    s = InStr(1, t, "ba", vbTextCompare) & InStr(1, t, "BA", vbBinaryCompare) & InStr(2, t, "a", 1) & InStr(2, t, "a", 0) & InStr(4, t, "AB", 1) & " "
    s = s & InStr(1, ChrW(201) & "x", ChrW(233), 1) & InStr(1, ChrW(233), "e", 1) & InStr(1, "Stra" & ChrW(223) & "e", "SS", 1) & InStr(1, ChrW(1066), ChrW(1098), 1) & InStr(1, ChrW(962), ChrW(963), 1) & InStr(1, ChrW(8490), "k", 1) & " "
    s = s & InStr(1, "abc", "", 1) & InStr(5, "abc", "", 1) & InStr(1, "", "", 1) & InStr(1, 12345, "3", 1) & " "
    On Error Resume Next
    v = InStr(1, "a", "a", 2): s = s & Failure()
    v = InStr(1, "a", "a", -1): s = s & Failure()
    v = InStr(1, "a", "a", 3): s = s & v & Failure()
    v = InStr(1, "a", "a", 99999): s = s & Failure()
    v = InStr(1, "a", "a", Null): s = s & Failure()
    v = InStr(0, "a", "a", 1): s = s & Failure()
    v = InStr(1, Null, "a", 1): s = s & VarType(v) & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
