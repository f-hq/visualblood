Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date: d = DateSerial(2024, 3, 5) + TimeSerial(14, 7, 9)
    Dim a As String: a = Format$(d, "yyyy-mm-dd") & "|" & Format$(d, "yy/m/d")
    Dim b As String: b = Format$(d, "ddd") & "," & Format$(d, "dddd") & "," & Format$(d, "mmm") & "," & Format$(d, "mmmm")
    Dim c As String: c = Format$(d, "hh:nn:ss") & "|" & Format$(d, "h:n:s AM/PM")
    Dim e As String: e = Format$(d, "q") & "," & Format$(d, "y") & "," & Format$(d, "w")
    Probe = "8|" & a & "|" & b & "|" & c & "|" & e
End Function
