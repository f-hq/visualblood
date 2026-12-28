Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Date: d1 = DateSerial(2023, 12, 31)
    Dim d2 As Date: d2 = DateSerial(2024, 1, 1)
    Dim d3 As Date: d3 = DateSerial(2024, 7, 15)
    Dim dy As Long: dy = DateDiff("yyyy", d1, d2)
    Dim dq As Long: dq = DateDiff("q", d1, d2)
    Dim dm As Long: dm = DateDiff("m", d1, d2)
    Dim dd As Long: dd = DateDiff("d", d1, d2)
    Dim pq As Long: pq = DatePart("q", d3)
    Dim py As Long: py = DatePart("y", d3)
    Dim pw As Long: pw = DatePart("ww", d3, vbSunday, vbFirstJan1)
    Probe = "8|diff=" & dy & "," & dq & "," & dm & "," & dd & "|part=" & pq & "," & py & "," & pw
End Function
