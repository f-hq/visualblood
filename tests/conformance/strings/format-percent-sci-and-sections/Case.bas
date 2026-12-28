Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim f1 As String, f2 As String, f3 As String
    f1 = Format$(5.5, "+0.00;-0.00;zero")
    f2 = Format$(-2.25, "+0.00;-0.00;zero")
    f3 = Format$(0, "+0.00;-0.00;zero")
    Probe = "8|" & f1 & "|" & f2 & "|" & f3 & "|" & _
            Format$(0.125, "0.0%") & "|" & _
            Format$(1234.5, "0.00E+00") & "|" & _
            Format$(7, "0000")
End Function
