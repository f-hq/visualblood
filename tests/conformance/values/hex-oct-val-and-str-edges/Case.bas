Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Probe = "8|" & Hex(-1%) & "|" & Hex(-1&) & "|" & Oct(-1%) & "|" & Oct(-1&) & "|" & _
            CStr(Val("  12.5abc")) & "|" & CStr(Val("&HFF")) & "|" & CStr(Val("&O77")) & "|" & _
            CStr(Val("1 2 3")) & "|[" & Str(42) & "]|[" & Str(-42) & "]"
End Function
