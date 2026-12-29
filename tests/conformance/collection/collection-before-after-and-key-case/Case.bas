Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "mid", "m"
    c.Add "first", "f", Before:=1
    c.Add "last", "l", After:=2
    c.Add "second", "s", After:=1
    Dim eDup As Long
    On Error Resume Next
    c.Add "dup", "M"
    eDup = Err.Number: Err.Clear
    On Error GoTo 0
    c.Remove "m"
    Dim item As Variant, log As String
    For Each item In c
        log = log & item & ","
    Next item
    Probe = "8|" & log & "cnt=" & c.Count & "|dup=" & eDup
End Function
