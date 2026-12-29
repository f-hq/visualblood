Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As Single: s = 2.5!
    Dim i As Integer: i = 3
    Dim l As Long: l = 4
    Dim d As Double: d = 1.5#
    Dim c As Currency: c = 2.25@
    Dim v1 As Variant: v1 = s + i
    Dim v2 As Variant: v2 = s + l
    Dim v3 As Variant: v3 = s + d
    Dim v4 As Variant: v4 = s + c
    Probe = "8|" & VarType(v1) & ":" & v1 & "|" & VarType(v2) & ":" & v2 & "|" & _
            VarType(v3) & ":" & v3 & "|" & VarType(v4) & ":" & v4
End Function
