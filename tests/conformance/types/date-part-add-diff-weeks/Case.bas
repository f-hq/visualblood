Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    d = DateSerial(2026, 3, 5)
    Probe = "8|" & CStr(DatePart("w", d, vbMonday)) & "|" & CStr(DatePart("ww", d, vbMonday, vbFirstFourDays)) & "|" & Format$(DateAdd("w", 5, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("y", 5, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("ww", 2, d), "yyyy-mm-dd") & "|" & CStr(DateDiff("ww", DateSerial(2026, 3, 1), DateSerial(2026, 3, 8), vbMonday))
End Function
