Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & IsNumeric(5) & "," & IsNumeric("42") & "," & IsNumeric(" -3.5 ") & "," & IsNumeric("&H10") & "," & IsNumeric("abc") & "," & IsNumeric("") & "," & IsNumeric(Empty) & "," & IsNumeric(Null) & "," & IsNumeric(True) & "," & IsNumeric(#1/1/2020#)
End Function
