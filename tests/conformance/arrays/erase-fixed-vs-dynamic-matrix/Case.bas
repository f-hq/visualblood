Attribute VB_Name = "Case"
Option Explicit

Private Type PairRec
    n As Long
    s As String
End Type

Public Function Probe() As String
    Dim fn(1 To 2) As Long
    Dim fs(1 To 2) As String
    Dim fv(1 To 2) As Variant
    Dim fu(1 To 2) As PairRec
    fn(1) = 42: fs(1) = "hi": fv(1) = 99: fu(1).n = 7: fu(1).s = "ok"
    Erase fn, fs, fv, fu
    Dim fixedRes As String
    fixedRes = CStr(fn(1)) & "," & CStr(Len(fs(1))) & "," & CStr(VarType(fv(1))) & "," & CStr(fu(1).n) & "," & CStr(Len(fu(1).s)) & "," & CStr(UBound(fn))

    Dim dyn() As Long
    ReDim dyn(1 To 3)
    dyn(2) = 55
    Erase dyn
    Dim isArr As Boolean: isArr = IsArray(dyn)
    Dim eUb As Long
    On Error Resume Next
    Err.Clear
    Dim u As Long: u = UBound(dyn)
    eUb = Err.Number
    On Error GoTo 0
    Probe = "8|" & fixedRes & "|dyn=" & CStr(isArr) & "," & CStr(eUb)
End Function
