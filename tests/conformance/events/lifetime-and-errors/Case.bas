Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim src As PhoneSource
    Dim a As New PhoneEar
    Dim b As New PhoneEar
    Dim s As String
    PhoneLog = ""
    Set src = New PhoneSource
    src.Name = "S"
    a.Name = "a": b.Name = "b"
    Set a.Phone = src
    Set b.Phone = src
    On Error Resume Next
    Err.Raise 5
    src.Fire 1
    PhoneLog = PhoneLog & CStr(Err.Number) & " "
    Set src = Nothing
    PhoneLog = PhoneLog & "gone "
    Set a = Nothing
    b.Ring
    Set b = Nothing
    s = PhoneLog
    Probe = CStr(VarType(s)) & "|" & s
End Function
