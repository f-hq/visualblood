Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As New EvSrc480, s2 As New EvSrc480
    s1.Tag = "A": s2.Tag = "B"
    Dim sink As New EvSink480
    sink.Bind s1
    s1.Fire 1
    s2.Fire 2
    sink.Bind s2
    s1.Fire 3
    s2.Fire 4
    sink.Unbind
    s2.Fire 5
    Probe = "8|" & sink.Log
End Function
