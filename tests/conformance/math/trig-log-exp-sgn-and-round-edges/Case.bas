Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As Byte: b = 7
    Dim i As Integer: i = -9
    Dim c As Currency: c = -4.25@
    Dim d As Variant: d = CDec("-3.5")
    Dim r1 As String
    r1 = VarType(Abs(b)) & ":" & Abs(b) & "," & VarType(Abs(i)) & ":" & Abs(i) & "," & _
         VarType(Abs(c)) & ":" & Abs(c) & "," & VarType(Abs(d)) & ":" & Abs(d)
    Dim r2 As String
    r2 = Round(0.5, 0) & "," & Round(1.5, 0) & "," & Round(2.5, 0) & "," & _
         Round(-1.5, 0) & "," & Round(-2.5, 0) & "," & Round(1.235, 2) & "," & Round(1.245, 2)
    Dim r3 As String
    r3 = Round(Sin(0.5), 6) & "," & Round(Cos(0.5), 6) & "," & Round(Tan(0.5), 6) & "," & _
         Round(Atn(1), 6) & "," & Round(Exp(1), 6) & "," & Round(Log(Exp(2)), 6) & "," & Sqr(9) & "," & Sgn(-5) & "," & Sgn(0) & "," & Sgn(5)
    Probe = "8|" & r1 & "|" & r2 & "|" & r3
End Function
