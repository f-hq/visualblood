Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dt As Date
    dt = #2/29/2024 2:05:09 PM#
    Probe = "8|" & Format$(dt, "yyyy-mm-dd hh:nn:ss") & "|" & _
            Format$(dt, "q") & "," & Format$(dt, "y") & "," & Format$(dt, "w") & "," & Format$(dt, "ww") & "|" & _
            Format$(dt, "ddd") & "," & Format$(dt, "mmm") & "|" & Format$(dt, "h:nn AM/PM")
End Function
