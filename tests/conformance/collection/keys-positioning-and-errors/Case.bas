Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "first", "k1"
    c.Add "third", "k3"
    c.Add "second", "k2", Before:=2
    c.Add "fourth", "k4", After:="k3"
    c.Add "zero", "k0", Before:="K1"
    Dim seq As String, it As Variant
    For Each it In c
        If Len(seq) > 0 Then seq = seq & ","
        seq = seq & CStr(it)
    Next it
    Dim ci As String: ci = c("K2")
    c.Remove "k2"
    Dim afterRem As String: afterRem = CStr(c.Count) & ":" & c(3)

    Dim eDup As Long, eMiss As Long, eOob As Long
    On Error Resume Next
    Err.Clear: c.Add "dup", "K1": eDup = Err.Number
    Err.Clear: Dim tmp As Variant: tmp = c("nope"): eMiss = Err.Number
    Err.Clear: tmp = c(99): eOob = Err.Number
    On Error GoTo 0
    Probe = "8|" & seq & "|" & ci & "|" & afterRem & "|e=" & CStr(eDup) & "," & CStr(eMiss) & "," & CStr(eOob)
End Function
