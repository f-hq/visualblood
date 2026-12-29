Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim base As Date: base = #1/15/2024 10:20:30 AM#
    Probe = "8|" & Format$(DateAdd("yyyy", 2, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("q", 2, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("m", 3, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("y", 10, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("d", -5, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("w", 4, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("ww", 2, base), "yyyy-mm-dd") & "|" & _
            Format$(DateAdd("h", 3, base), "hh:nn:ss") & "|" & _
            Format$(DateAdd("n", 45, base), "hh:nn:ss") & "|" & _
            Format$(DateAdd("s", 90, base), "hh:nn:ss")
End Function
