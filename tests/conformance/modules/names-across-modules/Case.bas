Attribute VB_Name = "Case"
Option Explicit

Private Function Secret() As String
    Secret = "case"
End Function

Private Function Twice(ByVal n As Long) As Long
    Twice = n * 20
End Function

Public Function Probe() As String
    Dim s As String
    NamesTotal = 3
    NamesHelper.NamesTotal = NamesHelper.NamesTotal + 1
    s = Secret() & " " & NamesCall() & " " & CStr(NamesTotal) & " "
    s = s & CStr(Twice(2)) & " " & CStr(NamesHelper.Twice(2)) & " " & NAMES_TAG & NamesHelper.NAMES_TAG & " "
    Call NamesHelper.NamesReset
    s = s & CStr(NamesTotal)
    Probe = CStr(VarType(s)) & "|" & s
End Function
