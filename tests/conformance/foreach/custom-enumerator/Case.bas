Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim t As New TeamList
    Dim o As Object
    Dim x As Variant
    Dim s As String
    t.Add "ann"
    t.Add "bob"
    For Each x In t
        s = s & x & " "
    Next x
    Set o = t
    For Each x In o
        s = s & x & CStr(t.Asked) & " "
    Next x
    s = s & t(2) & o(1) & CStr(t.Count)
    Probe = CStr(VarType(s)) & "|" & s
End Function
