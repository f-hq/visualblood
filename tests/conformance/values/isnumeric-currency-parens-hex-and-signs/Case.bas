Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String
    a = IsNumeric("$123") & "," & IsNumeric("1,234.5") & "," & IsNumeric("(5)") & "," & IsNumeric("1e3") & "," & IsNumeric("1d2")
    Dim b As String
    b = IsNumeric("&H10") & "," & IsNumeric("&O10") & "," & IsNumeric("  -42  ") & "," & IsNumeric("12-") & "," & IsNumeric("12+")
    Dim c As String
    c = IsNumeric("") & "," & IsNumeric(Empty) & "," & IsNumeric(Null) & "," & IsNumeric(True) & "," & IsNumeric(DateSerial(2024, 1, 1))
    Probe = "8|" & a & "|" & b & "|" & c
End Function
