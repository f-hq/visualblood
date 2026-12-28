Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Format(5, "000") & "|" & Format(1234.5, "$#,##0.00") & "|" & _
        Format(0.125, "0.0%") & "|" & Format(1234, "0.00E+00") & "|" & _
        Format("abc", ">") & "|" & Format("ABC", "<") & "|" & _
        Format(-5, "+0;-0;zero") & "|" & Format(0, "+0;-0;zero")
End Function
