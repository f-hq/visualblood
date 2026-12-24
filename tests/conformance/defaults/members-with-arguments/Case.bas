Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim g As New GridRow
    Dim f As New AmountField
    Dim d As New Doubler
    Dim o As Object
    Dim v As Variant
    Dim s As String
    g(1) = 4
    g(2) = g(1) + 1
    s = CStr(g(1)) & CStr(g.Cell(2)) & CStr(g(1) * g(2)) & " "
    Set o = g
    o(3) = 8
    s = s & CStr(o(3)) & CStr(g(3)) & " "
    f = 5
    Set v = f
    s = s & CStr(f) & CStr(f.Amount + f) & CStr(v + 1) & CStr(v * 3) & " "
    Set o = d
    s = s & CStr(d(4)) & CStr(o(5)) & " "
    Set o = New PlainThing
    On Error Resume Next
    v = o
    s = s & CStr(Err.Number) & " ": Err.Clear
    v = o(1)
    s = s & CStr(Err.Number) & " ": Err.Clear
    o = 1
    s = s & CStr(Err.Number) & " ": Err.Clear
    v = CStr(f(1))
    s = s & CStr(Err.Number) & " ": Err.Clear
    v = o.N(1)
    s = s & CStr(Err.Number)
    Probe = CStr(VarType(s)) & "|" & s
End Function
