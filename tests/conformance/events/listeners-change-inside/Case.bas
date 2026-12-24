Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim src As New RadioSource
    Dim a As New RadioEar
    Dim b As New RadioEar
    Dim c As New RadioEar
    Dim s As String
    RadioLog = ""
    a.Name = "a": b.Name = "b": c.Name = "c"
    Set a.Station = src
    Set b.Station = src
    Set a.Other = c
    a.Mode = 1
    src.Fire 1
    src.Fire 2
    a.Mode = 2
    Set a.Other = b
    src.Fire 3
    b.Mode = 0
    c.Mode = 3
    src.Fire 4
    src.Fire 5
    a.Mode = 4
    src.Fire 2
    s = RadioLog
    Probe = CStr(VarType(s)) & "|" & s
End Function
