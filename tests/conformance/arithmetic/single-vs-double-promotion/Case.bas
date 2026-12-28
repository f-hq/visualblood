Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As Single: s = 1.5!
    Dim i As Integer: i = 2
    Dim l As Long: l = 3
    Dim d As Double: d = 4.25#
    Dim r1 As Variant: r1 = s + i
    Dim r2 As Variant: r2 = s * l
    Dim r3 As Variant: r3 = s / i
    Dim r4 As Variant: r4 = s + d
    Dim r5 As Variant: r5 = s ^ 2
    Dim r6 As Variant: r6 = -s
    Probe = "8|" & VarType(r1) & ":" & r1 & "|" & VarType(r2) & ":" & r2 & "|" & VarType(r3) & ":" & r3 & "|" & VarType(r4) & ":" & r4 & "|" & VarType(r5) & ":" & r5 & "|" & VarType(r6) & ":" & r6
End Function
