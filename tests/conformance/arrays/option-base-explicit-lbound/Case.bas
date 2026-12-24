Attribute VB_Name = "Case"
Option Explicit
Option Base 1

Public Function Probe() As String
    Dim explicitArr(0 To 3) As Integer
    Dim implicitArr(3) As Integer
    Dim s As String
    s = CStr(LBound(explicitArr)) & "," & CStr(LBound(implicitArr))
    Probe = CStr(VarType(s)) & "|" & s
End Function
