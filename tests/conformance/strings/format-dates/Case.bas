Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    d = DateSerial(2026, 3, 5) + TimeSerial(14, 7, 9)
    Probe = "8|" & Format$(d, "yyyy-mm-dd") & "|" & Format$(d, "hh:nn:ss") & "|" & Format$(d, "yyyy-mm-dd hh:nn:ss") & "|" & Format$(d, "dd/mm/yy") & "|" & Format$(d, "h:nn AM/PM")
End Function
