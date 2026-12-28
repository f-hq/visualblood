Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim parts(1 To 7) As String
    parts(1) = CStr(CDec("6602346876188694799461995861.3") * CDec("1.2"))
    parts(2) = CStr(CDec("7202560228569485235776722757.8") * CDec("1.1"))
    parts(3) = CStr(CDec("7922816251426433759354395034") + CDbl(0.51))
    parts(4) = CStr(CDec("7922816251426433759354395034") + CSng(0.51))
    parts(5) = CStr(CDec("7922816251426433759354395034") + CDbl(0.5))

    Dim v As Variant
    On Error Resume Next
    Err.Clear: v = CDec(1) * 1E+300: parts(6) = "mul=" & Err.Number
    Err.Clear: v = CDec(1) + 1E+30: parts(7) = "add=" & Err.Number
    On Error GoTo 0

    Probe = "8|" & Join(parts, "|")
End Function
