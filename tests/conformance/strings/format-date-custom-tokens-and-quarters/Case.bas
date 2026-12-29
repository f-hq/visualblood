Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dt As Date: dt = DateSerial(2024, 3, 5) + TimeSerial(14, 5, 9)
    Dim m0 As Date: m0 = DateSerial(2024, 3, 5) + TimeSerial(0, 5, 0)
    Dim m12 As Date: m12 = DateSerial(2024, 3, 5) + TimeSerial(12, 5, 0)
    Dim a As String, b As String
    a = Format(dt, "yyyy/m/d h:n:s") & "|" & Format(dt, "ddd dddd mmm mmmm") & "|" & Format(dt, "q") & "|" & Format(dt, "y")
    b = Format(m0, "h:nn AM/PM") & "|" & Format(m12, "h:nn AM/PM") & "|" & Format(dt, "h:nn am/pm")
    Probe = "8|" & a & "||" & b
End Function
