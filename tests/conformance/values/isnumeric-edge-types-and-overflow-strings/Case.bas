Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = IsNumeric(#1/2/2024#) & "|" & IsNumeric(True) & "|" & IsNumeric(Empty) & "|" & IsNumeric(Null) & "|" & IsNumeric(CVErr(2042)) & "|" & IsNumeric("")
    b = IsNumeric("&HFF") & "|" & IsNumeric("&O77") & "|" & IsNumeric("1,234.56") & "|" & IsNumeric("(12.3)") & "|" & IsNumeric("12-") & "|" & IsNumeric("$5.00") & "|" & IsNumeric("1e309") & "|" & IsNumeric("1e308")
    Probe = "8|" & a & "||" & b
End Function
