Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = Val("1.5e2") & "|" & Val("1.5d-2") & "|" & Val(" 1 2 3 ") & "|" & Val("12.34.56") & "|" & Val("+42abc") & "|" & Val("- 7")
    b = Val("&H10") & "|" & Val("&HFFFF") & "|" & Val("&H10000") & "|" & Val("&O17") & "|" & Val("") & "|" & Val("abc")
    Probe = "8|" & a & "||" & b
End Function
