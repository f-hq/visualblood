Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = Format$(5, "+0;-0;Z;T") & "," & Format$(-5, "+0;-0;Z;T") & "," & Format$(0, "+0;-0;Z;T")
    Dim s2 As String: s2 = Format$(1234.5, "0.00E+00") & "," & Format$(0.005, "0.00E+00") & "," & Format$(12.5, "0.00e-00")
    Dim s3 As String: s3 = Format$(0.256, "0.0%") & "," & Format$(12.5, """USD ""0.00") & "," & Format$(7, "\a00")
    Dim s4 As String: s4 = Format$(Null, "0") & ":" & Len(Format$(Null, "0"))
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4
End Function
