Attribute VB_Name = "Case"
Option Explicit

Private Function CheckOpt(Optional ByVal a As Variant, Optional ByVal b As Variant = 7, Optional ByVal c As Long, Optional ByVal d As String = "def") As String
    Dim bs As String
    If IsNull(b) Then bs = "Null" Else bs = CStr(b)
    CheckOpt = CStr(IsMissing(a)) & ":" & CStr(VarType(a)) & "," & CStr(IsMissing(b)) & ":" & bs & "," & CStr(IsMissing(c)) & ":" & CStr(c) & "," & d
End Function

Public Function Probe() As String
    Dim s1 As String: s1 = CheckOpt()
    Dim s2 As String: s2 = CheckOpt(10, , 3)
    Dim s3 As String: s3 = CheckOpt(d:="named", c:=9)
    Dim s4 As String: s4 = CheckOpt(a:=Empty, b:=Null)
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4
End Function
