Attribute VB_Name = "Case"
Option Explicit

Private Function MinDivError() As Long
    Dim a As Integer
    Dim b As Integer
    Dim r As Integer
    a = -32767 - 1
    b = -1
    On Error Resume Next
    r = a \ b
    MinDivError = Err.Number
End Function

Private Function MinModText() As String
    Dim a As Integer
    Dim b As Integer
    Dim r As Integer
    a = -32767 - 1
    b = -1
    On Error Resume Next
    r = a Mod b
    MinModText = CStr(r) & "/" & CStr(Err.Number)
End Function

Private Function ZeroError(ByVal b As Double) As String
    Dim r As Long
    Dim s As String
    On Error Resume Next
    r = 7 \ b
    s = CStr(Err.Number)
    Err.Clear
    r = 7 Mod b
    ZeroError = s & "/" & CStr(Err.Number)
End Function

Public Function Probe() As String
    Dim s As String
    s = CStr(-7 \ 2) & "," & CStr(7 \ -2) & "," & CStr(-7 Mod -3) & "," & CStr(7.5 Mod 2)
    s = s & "," & CStr(VarType(7 \ 2)) & "," & CStr(VarType(7 Mod 2&))
    s = s & "," & CStr(MinDivError()) & "," & MinModText() & "," & ZeroError(0.4)
    Probe = CStr(VarType(s)) & "|" & s
End Function
