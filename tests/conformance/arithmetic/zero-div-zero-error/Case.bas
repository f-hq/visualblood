Attribute VB_Name = "Case"
Option Explicit

Private Function DivError(ByVal a As Double, ByVal b As Double) As Long
    Dim q As Double
    On Error Resume Next
    q = a / b
    DivError = Err.Number
End Function

Public Function Probe() As String
    Dim v As Variant
    Dim literalErr As Long
    Dim s As String
    On Error Resume Next
    v = 0 / 0
    literalErr = Err.Number
    On Error GoTo 0
    s = CStr(literalErr) & "," & CStr(DivError(0, 0)) & "," & CStr(DivError(-1, 0))
    Probe = CStr(VarType(s)) & "|" & s
End Function
