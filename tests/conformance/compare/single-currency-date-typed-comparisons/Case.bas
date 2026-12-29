Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As Single, s2 As Single: s1 = 0.1!: s2 = 0.4!
    Dim c1 As Currency, c2 As Currency: c1 = 1.25@: c2 = 1.49@
    Dim big1 As Currency, big2 As Currency
    big1 = 922337203685477.5806@: big2 = 922337203685477.5807@
    Dim d1 As Date, d2 As Date
    d1 = DateSerial(2024, 3, 15) + TimeSerial(8, 0, 0)
    d2 = DateSerial(2024, 3, 15) + TimeSerial(11, 0, 0)
    Dim tS As Boolean, tC As Boolean
    If s1 Then tS = True
    If c1 Then tC = True
    Probe = "8|" & (s1 = s2) & "|" & (s1 < s2) & "|" & (s1 = 0.1#) & "|" & (c1 = c2) & "|" & (c1 < c2) & "|" & (big1 < big2) & "|" & (big1 = big2) & "|" & (d1 = d2) & "|" & (d1 < d2) & "|" & tS & "|" & tC
End Function
