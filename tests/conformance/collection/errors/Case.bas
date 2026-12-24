Attribute VB_Name = "Case"
Option Explicit

Private Function Joined(ByVal c As Collection) As String
    Dim i As Long
    For i = 1 To c.Count
        Joined = Joined & CStr(c.Item(i)) & ","
    Next i
    Joined = Joined & " "
End Function

Public Function Probe() As String
    Dim c As New Collection
    Dim o As Object
    Dim n As Variant
    Dim s As String
    c.Add 10, "a"
    c.Add 20, "b"
    Set o = c
    On Error Resume Next
    n = c(0): s = s & CStr(Err.Number) & " ": Err.Clear
    n = c(3): s = s & CStr(Err.Number) & " ": Err.Clear
    n = c("zz"): s = s & CStr(Err.Number) & " ": Err.Clear
    n = c(Null): s = s & CStr(Err.Number) & " ": Err.Clear
    n = c(1.5): s = s & CStr(n) & CStr(Err.Number) & " ": Err.Clear
    c.Add 1, "A": s = s & CStr(Err.Number) & " ": Err.Clear
    c.Add 1, 5: s = s & CStr(Err.Number) & " ": Err.Clear
    c.Add 1, "k", 1, 1: s = s & CStr(Err.Number) & " ": Err.Clear
    c.Add 1, "k", 9: s = s & CStr(Err.Number) & " ": Err.Clear
    c.Add 1, "k", "zz": s = s & CStr(Err.Number) & " ": Err.Clear
    c.Add 1, "a", 9: s = s & CStr(Err.Number) & " ": Err.Clear
    c.Remove 9: s = s & CStr(Err.Number) & " ": Err.Clear
    c.Remove "zz": s = s & CStr(Err.Number) & " ": Err.Clear
    o(1) = 5: s = s & CStr(Err.Number) & " ": Err.Clear
    o.Count = 5: s = s & CStr(Err.Number) & " ": Err.Clear
    n = o: s = s & CStr(Err.Number) & " ": Err.Clear
    o.Missing: s = s & CStr(Err.Number) & " ": Err.Clear
    s = s & Joined(c)
    Probe = CStr(VarType(s)) & "|" & s
End Function
