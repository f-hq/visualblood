Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Format$(1234.5, "#,##0.00") & "|" & Format$(0.05, "0.0%") & "|" & _
        Format$(-42, "0;(0);""zero""") & "|" & Format$(0, "0;(0);""zero""") & "|" & _
        Format$(5, "0000") & "|" & Format$("abc", ">") & "|" & Format$("ABC", "<") & "|" & Format$(12345, "0.00E+00")
End Function
