Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As NothingItem
    Dim o As Object
    Dim v As Variant
    Dim s As String
    On Error Resume Next
    a.Num = 1
    s = s & CStr(Err.Number) & " ": Err.Clear
    s = s & CStr(a.Twice(2))
    s = s & CStr(Err.Number) & " ": Err.Clear
    o.Num = 1
    s = s & CStr(Err.Number) & " ": Err.Clear
    v = a
    s = s & CStr(Err.Number) & " ": Err.Clear
    With a
        s = s & CStr(Err.Number) & " "
        .Num = 1
        s = s & CStr(Err.Number) & " ": Err.Clear
    End With
    Set v = Nothing
    v.Num = 1
    s = s & CStr(Err.Number) & " " & Err.Description
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
