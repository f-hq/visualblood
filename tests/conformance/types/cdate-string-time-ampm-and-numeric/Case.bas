Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d0 As Date: d0 = CDate(0)
    Dim d1 As Date: d1 = CDate(1.5)
    Dim dm As Date: dm = CDate(-1.5)
    Dim d2 As Date: d2 = CDate("2024-03-15")
    Dim t1 As Date: t1 = CDate("14:30:15")
    Dim t2 As Date: t2 = CDate("2:30:15 PM")
    Dim t3 As Date: t3 = CDate("12:00:00 AM")
    Dim t4 As Date: t4 = CDate("12:00:00 PM")
    Probe = "8|" & Format(d0, "yyyy-mm-dd hh:nn") & "|" & Format(d1, "yyyy-mm-dd hh:nn") & "|" & Format(dm, "yyyy-mm-dd hh:nn") & "|" & Format(d2, "yyyy-mm-dd") & "|" & Format(t1, "hh:nn:ss") & "|" & Format(t2, "hh:nn:ss") & "|" & Format(t3, "hh:nn:ss") & "|" & Format(t4, "hh:nn:ss")
End Function
