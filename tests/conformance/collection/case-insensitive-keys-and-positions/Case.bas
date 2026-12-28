Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "first", "KeyA"
    c.Add "second", "keyb"
    c.Add "mid", "midk", Before:=2
    c.Add "tail", "tailk", After:="KEYB"
    On Error Resume Next
    c.Add "dup", "keya"
    Dim eDup As Long: eDup = Err.Number: Err.Clear
    On Error GoTo 0
    Dim lookup As String: lookup = c("KEYA") & "," & c("MidK")
    c.Remove 2
    Dim items As String
    Dim v As Variant
    For Each v In c
        If Len(items) > 0 Then items = items & ","
        items = items & v
    Next v
    Probe = "8|" & lookup & "|dup=" & eDup & "|cnt=" & c.Count & "|" & items
End Function
