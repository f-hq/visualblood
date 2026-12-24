Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As PlainItem
    Dim o As Object
    Dim v As Variant
    Dim w As Variant
    Dim s As String
    Set a = New PlainItem
    Set o = a
    Set v = a
    On Error Resume Next
    o.Missing
    s = s & CStr(Err.Number) & " " & Err.Description & " ": Err.Clear
    o.Hidden
    s = s & CStr(Err.Number) & " ": Err.Clear
    w = v
    s = s & CStr(Err.Number) & " " & CStr(IsEmpty(w)) & " ": Err.Clear
    s = s & "x" & v
    s = s & CStr(Err.Number) & " ": Err.Clear
    w = 5
    w.Num = 1
    s = s & CStr(Err.Number) & " " & Err.Description & " ": Err.Clear
    Set a = w
    s = s & CStr(Err.Number) & " " & CStr(a Is Nothing) & " ": Err.Clear
    s = s & CStr(w Is Nothing)
    s = s & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
