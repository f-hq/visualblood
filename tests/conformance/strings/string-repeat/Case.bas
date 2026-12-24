Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    s = String(3, "xy") & String$(2, 65) & String(2, "65") & "[" & String(0, "a") & "]" & String(1.5, 65.5) & " "
    s = s & AscW(String(1, 322)) & "," & AscW(String(1, 128)) & "," & AscW(String(1, -1)) & "," & AscW(String(1, True)) & "," & Len(String(1, Empty)) & "," & AscW(String(1, ChrW(937))) & " "
    s = s & VarType(String(1, "a")) & VarType(String$(1, "a")) & VarType(String(2, Null)) & " "
    On Error Resume Next
    v = String(-1, "a"): s = s & Failure()
    v = String(2, ""): s = s & Failure()
    v = String(Null, "a"): s = s & Failure()
    v = String(1, 70000): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
