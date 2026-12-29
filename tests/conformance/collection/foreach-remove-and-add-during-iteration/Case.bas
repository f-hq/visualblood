Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "a", "k1"
    c.Add "b", "k2"
    c.Add "c", "k3"
    c.Add "d", "k4"
    Dim v As Variant, log1 As String
    For Each v In c
        log1 = log1 & CStr(v)
        If v = "b" Then c.Remove "k2"
    Next v
    Dim log2 As String
    For Each v In c
        log2 = log2 & CStr(v)
        If v = "a" Then c.Add "e", "k5"
    Next v
    Dim log3 As String
    For Each v In c
        log3 = log3 & CStr(v)
    Next v
    Probe = "8|" & log1 & "|" & log2 & "|" & log3 & "|" & c.Count
End Function
