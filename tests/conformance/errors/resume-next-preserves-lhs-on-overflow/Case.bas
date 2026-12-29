Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As Byte: b = 5
    Dim c As Currency: c = 1.25@
    Dim s As Single: s = 1.5!
    Dim vBig As Variant: vBig = 300
    Dim vHuge As Variant: vHuge = 1E+20
    Dim vInf As Variant: vInf = 1E+300
    Dim e1 As Long, e2 As Long, e3 As Long
    On Error Resume Next
    Err.Clear: b = vBig + 1: e1 = Err.Number
    Err.Clear: c = vHuge + 1: e2 = Err.Number
    Err.Clear: s = vInf + 1: e3 = Err.Number
    On Error GoTo 0
    Probe = "8|" & b & ":E" & e1 & "|" & CStr(c) & ":E" & e2 & "|" & CStr(s) & ":E" & e3
End Function
