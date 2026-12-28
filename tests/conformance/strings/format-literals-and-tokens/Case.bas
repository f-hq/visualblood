Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    d = DateSerial(2026, 3, 5) + TimeSerial(14, 7, 9)
    Dim s1 As String, s2 As String, s3 As String, s4 As String, s5 As String
    s1 = Format(Null, "0;0;0;N/A")
    s2 = Format$(5, """#""0") & "|" & Format$(5, "\#0") & "|" & Format$(5, """val:"" 0.00")
    s3 = Format$(d, "ddd, mmm d, yyyy") & "|" & Format$(d, "dddd, mmmm d")
    s4 = Format$(d, "h:mm:ss") & "|" & Format$(d, "hh:mm") & "|" & Format$(d, "q") & "|" & Format$(d, "y")
    s5 = Format$(d, "yyyy""-""mm""-""dd") & "|" & Format$(d, "yyyy\-mm\-dd")
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5
End Function
