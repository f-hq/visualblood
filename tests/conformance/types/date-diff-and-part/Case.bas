Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Date
    Dim b As Date
    a = DateSerial(2024, 12, 31) + TimeSerial(23, 30, 0)
    b = DateSerial(2025, 1, 2) + TimeSerial(1, 0, 0)
    Probe = "8|" & DateDiff("yyyy", a, b) & "," & DateDiff("q", a, b) & "," & DateDiff("m", a, b) & "," & DateDiff("d", a, b) & "," & DateDiff("h", a, b) & "," & DateDiff("n", a, b) & "," & DateDiff("s", a, b) & "|" & DatePart("yyyy", b) & "," & DatePart("q", b) & "," & DatePart("m", b) & "," & DatePart("y", b) & "," & DatePart("d", b) & "," & DatePart("w", b, vbMonday) & "," & DatePart("ww", b, vbMonday, vbFirstJan1) & "," & DatePart("h", b)
End Function
