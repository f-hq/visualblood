Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = CStr(Int(-2.5)) & "," & CStr(Fix(-2.5)) & "," & CStr(Int(-3.1)) & "," & CStr(Fix(-3.1))
    s = s & "|" & CStr(Round(-2.5)) & "," & CStr(Round(-1.5)) & "," & CStr(Round(-0.5)) & "," & CStr(Round(0.5)) & "," & CStr(Round(1.5)) & "," & CStr(Round(2.5))
    s = s & "|" & CStr(CInt(32767.4)) & "," & CStr(CByte(-0.4)) & "," & CStr(CByte(255.4))
    Dim e1 As Long, e2 As Long, e3 As Long
    On Error Resume Next
    Err.Clear: Dim a As Integer: a = CInt(32767.5): e1 = Err.Number
    Err.Clear: Dim b As Byte: b = CByte(-0.6): e2 = Err.Number
    Err.Clear: Dim c As Byte: c = CByte(255.5): e3 = Err.Number
    On Error GoTo 0
    Probe = "8|" & s & "|e=" & e1 & "," & e2 & "," & e3
End Function
