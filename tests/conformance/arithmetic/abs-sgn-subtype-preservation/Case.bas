Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a1 As Variant: a1 = Abs(CByte(5))
    Dim a2 As Variant: a2 = Abs(CInt(-5))
    Dim a3 As Variant: a3 = Abs(CLng(-5))
    Dim a4 As Variant: a4 = Abs(CSng(-1.5))
    Dim a5 As Variant: a5 = Abs(CCur("-2.25"))
    Dim a6 As Variant: a6 = Abs(CDec("-3.5"))
    Dim a7 As Variant: a7 = Abs("-4.5")
    Dim s1 As Variant: s1 = Sgn(CCur("-2.25"))
    Dim s2 As Variant: s2 = Sgn(CDec("3.5"))
    Dim s3 As Variant: s3 = Sgn(0)
    Dim eOv As Long
    On Error Resume Next
    Dim x As Variant: x = Abs(CInt(-32768))
    eOv = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & VarType(a1) & "," & VarType(a2) & "," & VarType(a3) & "," & VarType(a4) & "," & VarType(a5) & "," & VarType(a6) & "," & VarType(a7) & ":" & a7 & "|sgn=" & VarType(s1) & ":" & s1 & "," & VarType(s2) & ":" & s2 & "," & VarType(s3) & ":" & s3 & "|ov=" & eOv
End Function
