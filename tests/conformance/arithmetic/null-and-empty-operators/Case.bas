Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n As Variant: n = Null
    Dim e As Variant
    Dim r As String
    r = CStr(IsNull(n + 1)) & "," & CStr(IsNull(n - 1)) & "," & CStr(IsNull(n * 0)) & "," & CStr(IsNull(n / 2))
    r = r & "|" & CStr(IsNull(n \ 2)) & "," & CStr(IsNull(n Mod 2)) & "," & CStr(IsNull(n ^ 2)) & "," & CStr(IsNull(n + "a"))
    r = r & "|" & (n & "a") & "," & ("b" & n) & "," & CStr(IsNull(n & n)) & "," & CStr(VarType(n & n))
    r = r & "|" & CStr(False And n) & "," & CStr(IsNull(True And n)) & "," & CStr(True Or n) & "," & CStr(IsNull(False Or n))
    r = r & "|" & CStr(IsNull(Not n)) & "," & CStr(IsNull(n = n)) & "," & CStr(IsNull(n <> 1)) & "," & CStr(IsNull(n < 5))
    r = r & "|" & CStr(e + 5) & "," & CStr(VarType(e + 5)) & "," & CStr(e & "x") & "," & CStr(e = 0) & "," & CStr(e = "")
    Probe = "8|" & r
End Function
