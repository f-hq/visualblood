Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Val("  12 34.5abc") & "|" & Val("&HFF") & "," & Val("&HFFFF") & "," & Val("&H10000") & _
        "|" & Val("&O17") & "," & Val("1.5d2") & "," & Val("") & "," & Val("abc")
End Function
