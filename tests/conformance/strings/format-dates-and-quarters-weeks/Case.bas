Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dt As Date: dt = DateSerial(2024, 3, 15) + TimeSerial(14, 5, 9)
    Probe = "8|" & Format$(dt, "yyyy/mm/dd hh:nn:ss") & "|" & Format$(dt, "ddd") & "," & Format$(dt, "dddd") & "|" & Format$(dt, "mmm") & "," & Format$(dt, "mmmm") & "|" & Format$(dt, "q") & "," & Format$(dt, "y") & "," & Format$(dt, "w") & "|" & Format$(dt, "hh:mm:ss AM/PM")
End Function
