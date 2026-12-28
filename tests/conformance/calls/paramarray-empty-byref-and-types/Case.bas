Attribute VB_Name = "Case"
Option Explicit

Private Function InspectPA(ParamArray args() As Variant) As String
    Dim s As String: s = CStr(IsArray(args)) & ":" & LBound(args) & ".." & UBound(args)
    If UBound(args) >= 0 Then
        args(0) = args(0) + 10
        s = s & ":" & VarType(args(0)) & "," & args(0)
    End If
    InspectPA = s
End Function

Public Function Probe() As String
    Dim x As Long: x = 5
    Dim r0 As String: r0 = InspectPA()
    Dim r1 As String: r1 = InspectPA(x, "hi")
    Probe = "8|" & r0 & "|" & r1 & "|x=" & x
End Function
