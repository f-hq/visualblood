Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As Object
    Dim n As Long
    Dim i As Integer
    Dim v As Variant
    Dim s As String
    Set o = New LateItem
    o.Num = 5
    o.Tag = "t" & o.Num
    o.Bump n
    o.Bump (n)
    o.Bump o.Num
    o.Bump 7
    o.BumpAny n
    s = CStr(n) & " " & CStr(o.Num) & " " & o.Tag & " " & CStr(o.Add("3", 4)) & " " & CStr(IsEmpty(o.Bump(n))) & " "
    On Error Resume Next
    i = 1
    o.Bump i
    s = s & CStr(Err.Number) & CStr(i) & " ": Err.Clear
    v = 1&
    o.Bump v
    s = s & CStr(Err.Number) & CStr(v) & " ": Err.Clear
    o.Add 1
    s = s & CStr(Err.Number) & " ": Err.Clear
    o.Add 1, 2, 3
    s = s & CStr(Err.Number) & " ": Err.Clear
    o.Fixed = 1
    s = s & CStr(Err.Number) & " ": Err.Clear
    o.Add "x", 1
    s = s & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
