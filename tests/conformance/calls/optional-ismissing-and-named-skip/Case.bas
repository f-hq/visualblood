Attribute VB_Name = "Case"
Option Explicit

Private Function CheckOpt(Optional ByVal a As Variant, Optional ByVal b As Long = 7, Optional ByVal c As Variant = "def") As String
    CheckOpt = CStr(IsMissing(a)) & "," & VarType(a) & "|" & CStr(IsMissing(b)) & "," & b & "|" & CStr(IsMissing(c)) & "," & CStr(c)
End Function

Public Function Probe() As String
    Dim r1 As String: r1 = CheckOpt()
    Dim r2 As String: r2 = CheckOpt(Empty)
    Dim r3 As String: r3 = CheckOpt(c:="custom", a:=42)
    Probe = "8|" & r1 & "||" & r2 & "||" & r3
End Function
