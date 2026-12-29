Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "first", "Alpha"
    c.Add "second", "Beta"
    c.Add "beforeB", "Mid", Before:="BETA"
    c.Add "afterA", "Two", After:=1
    Dim s As String, v As Variant
    For Each v In c
        s = s & v & ","
    Next v
    Dim eDup As Long, eMiss As Long, eZero As Long, eHi As Long, tmp As Variant
    On Error Resume Next
    Err.Clear
    c.Add "dup", "alpha"
    eDup = Err.Number
    Err.Clear
    tmp = c("no_such_key")
    eMiss = Err.Number
    Err.Clear
    tmp = c(0)
    eZero = Err.Number
    Err.Clear
    tmp = c(c.Count + 1)
    eHi = Err.Number
    c.Remove "ALPHA"
    Probe = "8|" & s & "|" & c.Count & "|" & eDup & "," & eMiss & "," & eZero & "," & eHi
End Function
