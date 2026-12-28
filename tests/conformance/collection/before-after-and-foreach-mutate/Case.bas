Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "a", "k1"
    c.Add "c", "k3"
    c.Add "b", "k2", Before:=2
    c.Add "d", "k4", After:="k3"
    c.Add "z", "k0", Before:="K1"
    Dim s As String, v As Variant
    For Each v In c
        s = s & v
    Next
    s = s & "|" & c("K2")
    On Error Resume Next
    c.Add "dup", "K1"
    s = s & "|E" & Err.Number
    Err.Clear
    Dim x As Variant
    x = c(0)
    s = s & "|E" & Err.Number
    Err.Clear
    Dim c2 As New Collection
    c2.Add "p"
    c2.Add "q"
    c2.Add "r"
    Dim out2 As String
    For Each v In c2
        out2 = out2 & v
        If v = "p" Then c2.Remove 2
    Next
    s = s & "|" & out2 & ":" & c2.Count
    Dim c3 As New Collection
    c3.Add "a"
    c3.Add "b"
    c3.Add "c"
    Dim out3 As String
    For Each v In c3
        out3 = out3 & v
        If v = "b" Then c3.Remove 2
    Next
    s = s & "|" & out3 & ":" & c3.Count
    Dim c4 As New Collection
    c4.Add "x"
    c4.Add "y"
    Dim out4 As String
    For Each v In c4
        out4 = out4 & v
        If v = "x" Then c4.Add "z"
    Next
    s = s & "|" & out4 & ":" & c4.Count
    Probe = s
End Function
