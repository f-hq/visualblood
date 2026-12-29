Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & CStr(Val("  +1.5e2abc")) & "|" & CStr(Val(" -3.25D-1")) & "|" & _
            CStr(Val("&HFF")) & "|" & CStr(Val("&O77")) & "|" & CStr(Val("1 2 3.5")) & "|" & CStr(Val("abc"))
End Function
