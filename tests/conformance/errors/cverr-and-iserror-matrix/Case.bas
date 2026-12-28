Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim e As Variant
    e = CVErr(2042)
    Dim eAssign As Long, eIf As Long, eCmp As Long
    Dim n As Long
    On Error Resume Next
    n = e
    eAssign = Err.Number: Err.Clear
    If e Then n = 1
    eIf = Err.Number: Err.Clear
    Dim b As Boolean: b = (e = CVErr(2042))
    eCmp = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & CStr(IsError(e)) & "|" & CStr(VarType(e)) & "|" & CStr(e) & "|" & _
        CStr(CLng(e)) & "|" & CStr(eAssign) & "," & CStr(eIf) & "," & CStr(eCmp)
End Function
