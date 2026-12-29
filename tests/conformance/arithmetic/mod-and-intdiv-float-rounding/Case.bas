Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Long: d1 = 3.5 \ 2
    Dim d2 As Long: d2 = 4.5 \ 2
    Dim d3 As Long: d3 = 7 \ 2.5
    Dim m1 As Long: m1 = 5.5 Mod 2
    Dim m2 As Long: m2 = -5.5 Mod 2
    Dim m3 As Long: m3 = 6.5 Mod 2
    Dim b1 As Long: b1 = True \ True
    Dim e0 As Long
    On Error Resume Next
    Dim x As Long: x = 10 \ 0
    e0 = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & d1 & "," & d2 & "," & d3 & "|" & m1 & "," & m2 & "," & m3 & "|" & b1 & "|e=" & e0
End Function
