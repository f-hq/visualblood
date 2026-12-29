Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim fmt As String
    fmt = "#,##0.00;(#,##0.00);""zero"""
    Dim s1 As String, s2 As String, s3 As String, s4 As String
    s1 = Format$(1234.5, fmt)
    s2 = Format$(-42.1, fmt)
    s3 = Format$(0, fmt)
    s4 = Format$(0.125, "0.0%") & "|" & Format$(7, "0000")
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4
End Function
