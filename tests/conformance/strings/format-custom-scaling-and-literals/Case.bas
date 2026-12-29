Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = Format(1234567, "#,##0,") & "|" & Format(1234567, "#,##0,,") & "|" & Format(1234567, "#,##0.0,,")
    b = Format(5, "\000") & "|" & Format(5, """0""0") & "|" & Format(0.125, "0.0%") & "|" & Format(0.5, ".00") & "|" & Format(-0.001, "0.00")
    Probe = "8|" & a & "||" & b
End Function
