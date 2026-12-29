Attribute VB_Name = "Case"
Option Explicit

Private Function FmtV(ByVal v As Variant) As String
    If IsNull(v) Then FmtV = "NULL" Else FmtV = VarType(v) & ":" & CStr(v)
End Function

Public Function Probe() As String
    Dim a As String, b As String
    a = Hex(0.5) & "|" & Hex(1.5) & "|" & Hex(2.5) & "|" & Hex(-1) & "|" & Hex(-1&) & "|" & Hex(CByte(255))
    b = Oct(-1) & "|" & Oct(-1&) & "|" & FmtV(Hex(Null)) & "|" & FmtV(Hex(Empty)) & "|" & FmtV(Oct(Null)) & "|" & FmtV(Oct(Empty))
    Probe = "8|" & a & "||" & b
End Function
