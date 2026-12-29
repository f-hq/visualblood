Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = Format$(1234567, "#,##0,")
    Dim s2 As String: s2 = Format$(1234567, "#,##0,,")
    Dim s3 As String: s3 = Format$(42, "\000")
    Dim s4 As String: s4 = Format$(0.256, "0.0%")
    Dim s5 As String: s5 = Format$(1234.5, "0.00E+00")
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5
End Function
