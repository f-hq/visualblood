Attribute VB_Name = "Case"
Option Explicit

Private Function Fmt(ByVal v As Variant) As String
    If IsNull(v) Then Fmt = "N" Else Fmt = CStr(v)
End Function

Public Function Probe() As String
    Dim n As Variant: n = Null
    Dim a As String: a = Fmt(True And n) & "," & Fmt(False And n) & "," & Fmt(n And True) & "," & Fmt(n And False)
    Dim o As String: o = Fmt(True Or n) & "," & Fmt(False Or n) & "," & Fmt(n Or True) & "," & Fmt(n Or False)
    Dim i As String: i = Fmt(True Imp n) & "," & Fmt(False Imp n) & "," & Fmt(n Imp True) & "," & Fmt(n Imp False)
    Dim e As String: e = Fmt(True Eqv n) & "," & Fmt(False Eqv n) & "," & Fmt(True Xor n) & "," & Fmt(Not n)
    Dim vt As String: vt = VarType(True And 1) & "," & VarType(CByte(3) Or CByte(4)) & "," & VarType(CInt(1) Xor CLng(2))
    Probe = "8|" & a & "|" & o & "|" & i & "|" & e & "|" & vt
End Function
