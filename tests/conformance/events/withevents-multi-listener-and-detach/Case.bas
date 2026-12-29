Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim e As New EvtSrc560
    Dim s1 As New EvtSub560
    Dim s2 As New EvtSub560
    s1.Delta = 10: s2.Delta = 100
    Set s1.Src = e
    Set s2.Src = e
    Dim tot As Long
    e.Fire "a", tot
    Set s1.Src = Nothing
    e.Fire "b", tot
    Dim e2 As New EvtSrc560
    Set s2.Src = e2
    e.Fire "c", tot
    e2.Fire "d", tot
    Probe = "8|" & tot & "|" & s1.Log & "|" & s2.Log
End Function
