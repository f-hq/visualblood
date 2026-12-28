Attribute VB_Name = "Case"
Option Explicit

Private Function TryStr(ByVal tag As String, ByVal errNum As Long, ByVal valStr As String) As String
    If errNum <> 0 Then
        TryStr = tag & ":E" & CStr(errNum)
    Else
        TryStr = tag & ":" & valStr
    End If
End Function

Public Function Probe() As String
    Dim e1 As Variant, e2 As Variant, e0 As Variant
    Dim rEqSame As String, rEqDiff As String, rLt As String, rEqNum As String, rEqStr As String
    Dim rClng As String, rCint As String, rCdbl As String, rCbool7 As String, rCbool0 As String, rAdd As String
    Dim b As Boolean, l As Long, i As Integer, d As Double, v As Variant
    e1 = CVErr(2042)
    e2 = CVErr(7)
    e0 = CVErr(0)

    On Error Resume Next
    Err.Clear: b = (e1 = CVErr(2042)): rEqSame = TryStr("eqSame", Err.Number, CStr(b))
    Err.Clear: b = (e1 = e2): rEqDiff = TryStr("eqDiff", Err.Number, CStr(b))
    Err.Clear: b = (e2 < e1): rLt = TryStr("lt", Err.Number, CStr(b))
    Err.Clear: b = (e2 = 7): rEqNum = TryStr("eqNum", Err.Number, CStr(b))
    Err.Clear: b = (e2 = "Error 7"): rEqStr = TryStr("eqStr", Err.Number, CStr(b))
    Err.Clear: l = CLng(e2): rClng = TryStr("clng", Err.Number, CStr(l))
    Err.Clear: i = CInt(e2): rCint = TryStr("cint", Err.Number, CStr(i))
    Err.Clear: d = CDbl(e2): rCdbl = TryStr("cdbl", Err.Number, CStr(d))
    Err.Clear: b = CBool(e2): rCbool7 = TryStr("cbool7", Err.Number, CStr(b))
    Err.Clear: b = CBool(e0): rCbool0 = TryStr("cbool0", Err.Number, CStr(b))
    Err.Clear: v = e2 + 1: rAdd = TryStr("add", Err.Number, CStr(v))
    On Error GoTo 0

    Probe = "8|" & CStr(VarType(e1)) & "|" & TypeName(e1) & "|" & CStr(IsError(e1)) & "|" & CStr(IsError(7)) & "|" & CStr(e2) & "|" & CStr(e0) & "|" & rEqSame & "|" & rEqDiff & "|" & rLt & "|" & rEqNum & "|" & rEqStr & "|" & rClng & "|" & rCint & "|" & rCdbl & "|" & rCbool7 & "|" & rCbool0 & "|" & rAdd
End Function
