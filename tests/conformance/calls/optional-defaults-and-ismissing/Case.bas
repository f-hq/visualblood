Attribute VB_Name = "Case"
Option Explicit

Private Function CheckOpt(Optional ByVal n As Long = 42, Optional ByVal s As String = "hi", Optional ByVal b As Boolean = True, Optional ByVal v As Variant) As String
    CheckOpt = CStr(n) & "," & s & "," & CStr(b) & "," & CStr(IsMissing(v)) & ":" & TypeName(v)
End Function

Public Function Probe() As String
    Dim e As Variant
    Probe = "8|" & CheckOpt() & "|" & CheckOpt(7, , False, e) & "|" & CheckOpt(v:="ok")
End Function
