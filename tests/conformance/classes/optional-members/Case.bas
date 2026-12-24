Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    Dim b As Basket
    Dim o As Object
    Set b = New Basket
    s = b.Line(1) & b.Line(1, , 3) & b.Line(1, 2) & b.Line(c:="k", a:=4) & " " & b.Size & b.Size(4) & " "
    b.Size(2) = 10
    b.Size = 7
    s = s & b.Total & " "
    Set o = b
    s = s & o.Line(1) & o.Line(1, , 3) & o.Line(1, 2, 3) & " " & o.Size & o.Size(4)
    Probe = CStr(VarType(s)) & "|" & s
End Function
