Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As Single: s = 0.3!
    Dim r1 As String
    Select Case s
        Case 0! To 0.2!: r1 = "low"
        Case 0.25! To 0.4!: r1 = "mid"
        Case Else: r1 = "other"
    End Select
    Dim c As Currency: c = 1.5@
    Dim r2 As String
    Select Case c
        Case 1@ To 1.25@: r2 = "low"
        Case 1.3@ To 1.75@: r2 = "mid"
        Case Else: r2 = "other"
    End Select
    Dim dt As Date: dt = DateSerial(2024, 3, 15) + TimeSerial(10, 0, 0)
    Dim r3 As String
    Select Case dt
        Case DateSerial(2024, 3, 15) + TimeSerial(0, 0, 0) To DateSerial(2024, 3, 15) + TimeSerial(8, 0, 0): r3 = "early"
        Case DateSerial(2024, 3, 15) + TimeSerial(9, 0, 0) To DateSerial(2024, 3, 15) + TimeSerial(12, 0, 0): r3 = "mid"
        Case Else: r3 = "late"
    End Select
    Probe = "8|" & r1 & "|" & r2 & "|" & r3
End Function
