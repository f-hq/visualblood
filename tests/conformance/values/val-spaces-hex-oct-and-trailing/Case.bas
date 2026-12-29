Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String
    a = Val("  12 34.5") & "," & Val("&HFF") & "," & Val("&HFFFF") & "," & Val("&H10000") & "," & Val("&O10")
    Dim b As String
    b = Val("1.5D2") & "," & Val("1.5E+2") & "," & Val("- 5") & "," & Val("+ 5") & "," & Val("1,234") & "," & Val("0.5.6") & "," & Val("abc") & "," & Val("")
    Probe = "8|" & a & "|" & b
End Function
