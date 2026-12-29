Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As New CbnObj560
    Dim ch As New CbnObj560
    ch.Name = "kid"
    CallByName o, "Name", VbLet, "root"
    CallByName o, "Num", VbLet, 10
    CallByName o, "Child", VbSet, ch
    Dim g1 As String: g1 = CallByName(o, "Name", VbGet)
    Dim g2 As Long: g2 = CallByName(o, "Num", VbGet)
    Dim g3 As Long: g3 = CallByName(o, "AddPair", VbMethod, 3, 4)
    Dim g4 As String: g4 = CallByName(o, "Child", VbGet).Name
    Dim eMiss As Long, eArgs As Long
    On Error Resume Next
    Err.Clear: CallByName o, "NoSuch", VbGet: eMiss = Err.Number
    Err.Clear: CallByName o, "AddPair", VbMethod, 1: eArgs = Err.Number
    On Error GoTo 0
    Probe = "8|" & g1 & "|" & g2 & "|" & g3 & "|" & g4 & "|E" & eMiss & "|E" & eArgs
End Function
