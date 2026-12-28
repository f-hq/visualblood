Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim fmt As String: fmt = "#,##0.00;(#,##0.00);""zero"""
    Dim s1 As String: s1 = Format$(1234.5, fmt)
    Dim s2 As String: s2 = Format$(-42.1, fmt)
    Dim s3 As String: s3 = Format$(0, fmt)
    Dim s4 As String: s4 = Format$(0.256, "0.0%")
    Dim s5 As String: s5 = Format$(1234.5, "0.00E+00")
    Dim s6 As String: s6 = Format$(Empty, "000")
    Dim s7 As String: s7 = Format$(Null, "000")
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5 & "|[" & s6 & "]|[" & s7 & "]"
End Function
