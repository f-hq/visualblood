Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim src As New EvSrc
    Dim l1 As New EvSink
    Dim l2 As New EvSink
    l1.Init src, "L1", True
    l2.Init src, "L2", False
    Dim cancelled As Boolean
    cancelled = src.Fire("save")
    Probe = "8|" & CStr(cancelled) & "|" & l1.Log & "|" & l2.Log
End Function
