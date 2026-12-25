Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    d = DateSerial(2024, 1, 31) + TimeSerial(10, 20, 30)
    Probe = "8|" & Format$(DateAdd("m", 1, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("q", 1, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("yyyy", 1, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("d", -5, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("ww", 2, d), "yyyy-mm-dd") & "|" & Format$(DateAdd("h", 5, d), "hh:nn:ss") & "|" & Format$(DateAdd("n", 45, d), "hh:nn:ss") & "|" & Format$(DateAdd("s", -40, d), "hh:nn:ss")
End Function
