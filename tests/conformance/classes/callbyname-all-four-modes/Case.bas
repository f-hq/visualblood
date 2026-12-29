Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As New CbnBox480
    Dim child As New CbnBox480
    CallByName child, "Label", VbLet, "inner"
    CallByName b, "Label", VbLet, "outer"
    CallByName b, "Child", VbSet, child
    CallByName b, "Cell", VbLet, 2, "mid"
    Dim gotL As String: gotL = CallByName(b, "Label", VbGet)
    Dim gotC As String: gotC = CallByName(b, "Cell", VbGet, 2)
    Dim gotM As String: gotM = CallByName(b, "Describe", VbMethod, "!")
    Probe = "8|" & gotL & "|" & gotC & "|" & gotM
End Function
