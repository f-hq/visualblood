Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dt As Date
    dt = DateSerial(2024, 2, 29) + TimeSerial(14, 5, 9)
    Probe = "8|" & Format$(dt, "yyyy-mm-dd hh:nn:ss") & "|" & _
            Format$(dt, "ddd, mmm d, yyyy") & "|" & _
            Format$(dt, "dddd mmmm") & "|" & _
            Format$(dt, "h:nn:ss am/pm") & "|" & _
            Format$(DateSerial(2024, 1, 5) + TimeSerial(0, 7, 3), "h:nn am/pm")
End Function
