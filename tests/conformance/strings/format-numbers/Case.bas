Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim p1 As String
    Dim p2 As String
    Dim p3 As String
    Dim p4 As String
    Dim p5 As String
    Dim p6 As String
    Dim p7 As String
    Dim p8 As String
    p1 = Format$(12.3, "0.00")
    p2 = Format$(1234.5, "#,##0.00")
    p3 = Format$(0.256, "0.0%")
    p4 = Format$(1234.5, "0.00E+00")
    p5 = Format$(1, "Yes/No") & "," & Format$(0, "True/False") & "," & Format$(1, "On/Off")
    p6 = Format$(5, "0.0;(0.0);zero") & "," & Format$(-5, "0.0;(0.0);zero") & "," & Format$(0, "0.0;(0.0);zero")
    p7 = Format$("abC", ">") & "," & Format$("abC", "<")
    p8 = Format$(123, "@@@@@")
    Probe = "8|" & p1 & "|" & p2 & "|" & p3 & "|" & p4 & "|" & p5 & "|" & p6 & "|" & p7 & "|" & p8
End Function
