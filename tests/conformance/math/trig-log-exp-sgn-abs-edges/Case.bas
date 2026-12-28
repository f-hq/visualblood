Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim aInt As Variant: aInt = Abs(CInt(-5))
    Dim aLng As Variant: aLng = Abs(CLng(-50000))
    Dim aCur As Variant: aCur = Abs(CCur(-1.25))
    Dim aDec As Variant: aDec = Abs(CDec("-3.5"))
    Dim sg As String: sg = CStr(Sgn(-9)) & "," & CStr(Sgn(0)) & "," & CStr(Sgn(4.5))
    Dim tr As String
    tr = CStr(Round(Sqr(2), 6)) & "," & CStr(Round(Exp(1), 6)) & "," & CStr(Round(Log(Exp(2)), 6)) & "," & _
         CStr(Round(Atn(1) * 4, 6)) & "," & CStr(Round(Sin(Atn(1) * 2), 6)) & "," & CStr(Round(Cos(0), 6)) & "," & CStr(Round(Tan(Atn(1)), 6))
    Dim eSqr As Long, eLog As Long
    On Error Resume Next
    Err.Clear: Dim t As Double: t = Sqr(-1): eSqr = Err.Number
    Err.Clear: t = Log(0): eLog = Err.Number
    On Error GoTo 0
    Probe = "8|" & VarType(aInt) & ":" & aInt & "," & VarType(aLng) & ":" & aLng & "," & VarType(aCur) & ":" & aCur & "," & VarType(aDec) & ":" & CStr(aDec) & _
            "|" & sg & "|" & tr & "|e=" & CStr(eSqr) & "," & CStr(eLog)
End Function
