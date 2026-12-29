Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As Single, r1 As String
    For s = 0! To 0.45! Step 0.1!
        If Len(r1) > 0 Then r1 = r1 & ","
        r1 = r1 & Format(s, "0.0")
    Next s
    Dim c As Currency, r2 As String
    For c = 0.25@ To 1@ Step 0.25@
        If Len(r2) > 0 Then r2 = r2 & ","
        r2 = r2 & CStr(c)
    Next c
    Dim d As Date, r3 As String
    For d = DateSerial(2024, 3, 1) To DateSerial(2024, 3, 3) Step 1
        If Len(r3) > 0 Then r3 = r3 & ","
        r3 = r3 & Day(d)
    Next d
    Dim b As Byte, r4 As String
    For b = 0 To 4 Step 2
        If Len(r4) > 0 Then r4 = r4 & ","
        r4 = r4 & CStr(b)
    Next b
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4
End Function
