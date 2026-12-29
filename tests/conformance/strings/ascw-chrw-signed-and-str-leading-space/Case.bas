Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = AscW(ChrW(65)) & "|" & AscW(ChrW(&H7FFF)) & "|" & AscW(ChrW(&H8000&)) & "|" & AscW(ChrW(-1)) & "|" & VarType(AscW("A"))
    b = "[" & Str(0) & "]|[" & Str(5) & "]|[" & Str(-5) & "]|[" & Str(0.5) & "]|[" & Str(-0.5) & "]|[" & Str(1.25) & "]"
    Probe = "8|" & a & "||" & b
End Function
