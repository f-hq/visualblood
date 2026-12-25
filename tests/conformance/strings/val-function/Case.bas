Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & VarType(Val("5")) & "," & Val("  123abc") & "," & Val(" -3.5 ") & "," & Val("abc") & "," & Val("&H10") & "," & Val("&HFFFF") & "," & Val("&O17") & "," & Val("1 2 3") & "," & Val("1.5e2") & "," & Val("")
End Function
